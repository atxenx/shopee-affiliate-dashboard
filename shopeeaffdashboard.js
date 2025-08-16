import React, { useMemo, useRef, useState, useEffect } from "react";
import { Card, CardContent } from "@/components/ui/card";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Tabs, TabsList, TabsTrigger, TabsContent } from "@/components/ui/tabs";
import { Badge } from "@/components/ui/badge";
import { Upload, TrendingUp, TrendingDown, FileSpreadsheet, DollarSign, PieChart, Loader2, Sparkles, Lightbulb, TriangleAlert, FileText, ArrowDownToLine, ShoppingCart, Percent, Calculator, ListTree } from "lucide-react";
import { LineChart, Line, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer, BarChart, Bar, Legend } from "recharts";

/**
 * Affiliate ROI Dashboard
 * - Client-side only (no backend). Upload CSV/Excel from Shopee Affiliate.
 * - Auto-detects Thai column names (Sub_id1..5, ค่าคอมมิชชั่นสุทธิ(฿), เวลาที่สั่งซื้อ, สถานะการสั่งซื้อ, ชื่อรายการสินค้า)
 * - Lets you key in Ad Spend and Other Costs per SubID and calculates Profit/ROI.
 * - Shows KPIs, charts, tables, and plain-language insights & recommendations.
 *
 * Styling: Tailwind + shadcn/ui, charts: recharts
 *
 * Note: Styling has been updated to use a soft, pastel color palette for a clean and user-friendly look.
 */

// --- Helpers ---------------------------------------------------------------
const toNumber = (v) => {
  if (v === null || v === undefined) return 0;
  if (typeof v === "number") return isFinite(v) ? v : 0;
  let s = String(v).trim();
  if (!s) return 0;
  s = s.replace(/[,]/g, ""); // remove thousands
  s = s.replace(/%$/, "");
  const num = parseFloat(s);
  return isNaN(num) ? 0 : num;
};

const pretty = (n, digits = 2) => {
  if (n === null || n === undefined || isNaN(n)) return "0";
  return n.toLocaleString(undefined, { maximumFractionDigits: digits, minimumFractionDigits: 0 });
};

const prettyBaht = (n) => `฿${pretty(n, 2)}`;
const prettyPercent = (n) => `${(n * 100).toFixed(2)}%`;

// FIXED: Adjusted date parsing to avoid timezone issues.
// This function now correctly extracts year, month, and day based on the local date.
const dateOnly = (isoLike) => {
  if (!isoLike) return "";
  const d = new Date(isoLike);
  if (isNaN(d.getTime())) return String(isoLike).slice(0, 10);
  const year = d.getFullYear();
  const month = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
};

// Extract the first non-empty Sub_id* value
const extractSubId = (row, subKeys) => {
  for (const k of subKeys) {
    const v = row[k];
    if (v !== undefined && v !== null && String(v).trim() !== "") return String(v).trim();
  }
  return "(no-subid)";
};

// --- Default mappings for Shopee Affiliate (TH) ---------------------------
const DEFAULT_KEYS = {
  netCommission: "ค่าคอมมิชชั่นสุทธิ(฿)",
  orderStatus: "สถานะการสั่งซื้อ",
  orderTime: "เวลาที่สั่งซื้อ",
  productName: "ชื่อรายการสินค้า",
  overallOrderCommission: "มูลค่าซื้อ(฿)",
  subIds: ["Sub_id1", "Sub_id2", "Sub_id3", "Sub_id4", "Sub_id5"],
};

// --- Main Component --------------------------------------------------------
export default function AffiliateRoiDashboard() {
  const [rawRows, setRawRows] = useState([]);
  const [map, setMap] = useState(DEFAULT_KEYS);
  const [spendBySub, setSpendBySub] = useState({}); // { subid: { ad: number, other: number } }
  const [totalAdSpend, setTotalAdSpend] = useState("");
  const [filterStatus, setFilterStatus] = useState("ทั้งหมด");
  const fileRef = useRef();

  // New state to track if external scripts are loaded
  const [isScriptsLoaded, setIsScriptsLoaded] = useState(false);

  // Dynamically load external scripts (PapaParse and XLSX)
  useEffect(() => {
    const loadScript = (src, onloadCallback) => {
      const script = document.createElement('script');
      script.src = src;
      script.onload = onloadCallback;
      script.onerror = () => console.error(`Failed to load script: ${src}`);
      document.head.appendChild(script);
    };

    let papaLoaded = false;
    let xlsxLoaded = false;

    const checkAndSetLoaded = () => {
      if (papaLoaded && xlsxLoaded) {
        setIsScriptsLoaded(true);
      }
    };

    loadScript('https://cdnjs.cloudflare.com/ajax/libs/PapaParse/5.4.1/papaparse.min.js', () => {
      papaLoaded = true;
      checkAndSetLoaded();
    });

    loadScript('https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js', () => {
      xlsxLoaded = true;
      checkAndSetLoaded();
    });
  }, []);

  // Parse CSV/Excel client-side
  const handleFile = async (file) => {
    if (!file) return;
    const ext = file.name.toLowerCase().split(".").pop();
    if (["csv"].includes(ext) && window.Papa && window.Papa.parse) {
      window.Papa.parse(file, {
        header: true,
        skipEmptyLines: true,
        complete: (r) => setRawRows(r.data),
      });
    } else if (["xls", "xlsx"].includes(ext) && window.XLSX && window.XLSX.read) {
      const buf = await file.arrayBuffer();
      const wb = window.XLSX.read(buf, { type: "array" });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const json = window.XLSX.utils.sheet_to_json(ws, { defval: "" });
      setRawRows(json);
    } else {
      console.log("Unsupported file type or libraries not loaded.");
      // Using a console log instead of alert() to avoid blocking the UI.
    }
  };

  // Normalize rows to unified shape
  const rows = useMemo(() => {
    if (!rawRows?.length) return [];
    const { netCommission, orderStatus, orderTime, productName, overallOrderCommission, subIds } = map;
    return rawRows.map((r) => ({
      netCommission: toNumber(r[netCommission]),
      orderStatus: (r[orderStatus] ?? "").toString().trim(),
      orderTime: r[orderTime],
      orderDate: dateOnly(r[orderTime]),
      productName: (r[productName] ?? "").toString(),
      overallOrderCommission: toNumber(r[overallOrderCommission]),
      subid: extractSubId(r, subIds),
      _raw: r,
    }));
  }, [rawRows, map]);

  const filtered = useMemo(() => {
    if (filterStatus === "ทั้งหมด") return rows;
    return rows.filter((r) => r.orderStatus === filterStatus);
  }, [rows, filterStatus]);

  // New Memoized variable for date range
  const dateRange = useMemo(() => {
    if (filtered.length === 0) return null;
    const sortedDates = [...new Set(filtered.map(r => r.orderDate))].sort();
    if (sortedDates.length === 0) return null;
    const startDate = sortedDates[0];
    const endDate = sortedDates[sortedDates.length - 1];
    if (startDate === endDate) return startDate;
    return `${startDate} - ${endDate}`;
  }, [filtered]);

  const kpis = useMemo(() => {
    const totalCommission = filtered.reduce((s, r) => s + r.netCommission, 0);
    const totalOrders = filtered.length;
    const totalGMV = filtered.reduce((s, r) => s + r.overallOrderCommission, 0);
    const avgCommissionRate = totalGMV > 0 ? totalCommission / totalGMV : 0;
    const pending = filtered.filter((r) => r.orderStatus.includes("รอดำเนินการ")).length;
    const approved = filtered.filter((r) => r.orderStatus.includes("สำเร็จ") || r.orderStatus.includes("สำเร็จแล้ว") || r.orderStatus.includes("สำเร็จสมบูรณ์")).length;
    const rejected = filtered.filter((r) => r.orderStatus.includes("ยกเลิก") || r.orderStatus.includes("ปฏิเสธ") ).length;
    const avgPerOrder = totalOrders ? totalCommission / totalOrders : 0;
    return { totalCommission, totalOrders, avgPerOrder, pending, approved, rejected, totalGMV, avgCommissionRate };
  }, [filtered]);

  const byDate = useMemo(() => {
    const map = new Map();
    for (const r of filtered) {
      if (!map.has(r.orderDate)) map.set(r.orderDate, 0);
      map.set(r.orderDate, map.get(r.orderDate) + r.netCommission);
    }
    const arr = Array.from(map.entries()).map(([date, value]) => ({ date, value }));
    arr.sort((a, b) => a.date.localeCompare(b.date));
    return arr;
  }, [filtered]);

  const bySubId = useMemo(() => {
    const acc = new Map();
    for (const r of filtered) {
      if (!acc.has(r.subid)) acc.set(r.subid, { subid: r.subid, orders: 0, commission: 0 });
      const o = acc.get(r.subid);
      o.orders += 1;
      o.commission += r.netCommission;
    }
    const rows = Array.from(acc.values()).map((o) => {
      // Use state from the parent for calculation, as it's the source of truth
      const spend = toNumber(spendBySub[o.subid]?.ad) + toNumber(spendBySub[o.subid]?.other);
      const profit = o.commission - spend;
      const roi = spend > 0 ? (profit / spend) : null;
      return { ...o, spend, profit, roi };
    });
    rows.sort((a, b) => b.commission - a.commission);
    return rows;
  }, [filtered, spendBySub]);

  // Total profit calculation
  const totalProfit = useMemo(() => {
    const totalCommission = kpis.totalCommission;
    const totalSpendFromSubId = bySubId.reduce((s, r) => s + r.spend, 0);
    const totalAd = toNumber(totalAdSpend);
    const totalSpend = totalAd > 0 ? totalAd : totalSpendFromSubId;
    return totalCommission - totalSpend;
  }, [kpis.totalCommission, bySubId, totalAdSpend]);

  // Calculate total ROI
  const totalSpend = useMemo(() => {
    const totalSpendFromSubId = bySubId.reduce((s, r) => s + r.spend, 0);
    const totalAd = toNumber(totalAdSpend);
    return totalAd > 0 ? totalAd : totalSpendFromSubId;
  }, [bySubId, totalAdSpend]);

  const totalRoi = useMemo(() => {
    return totalSpend > 0 ? totalProfit / totalSpend : null;
  }, [totalProfit, totalSpend]);

  // Trend slope (simple) for insights
  const trend = useMemo(() => {
    if (byDate.length < 2) return { slope: 0, direction: "flat", text: "ยังไม่มีแนวโน้มที่ชัดเจน" };
    const n = byDate.length;
    const xs = byDate.map((_, i) => i + 1);
    const ys = byDate.map((d) => d.value);
    const xbar = xs.reduce((a, b) => a + b) / n;
    const ybar = ys.reduce((a, b) => a + b) / n;
    let num = 0, den = 0;
    for (let i = 0; i < n; i++) { num += (xs[i] - xbar) * (ys[i] - ybar); den += (xs[i] - xbar) ** 2; }
    const slope = den === 0 ? 0 : num / den;
    
    let direction = "flat";
    let text = "ทรงตัว";
    if (slope > 0.5) {
      direction = "up";
      text = "เพิ่มขึ้นอย่างต่อเนื่อง";
    } else if (slope > 0.05) {
      direction = "up";
      text = "เพิ่มขึ้นเล็กน้อย";
    } else if (slope < -0.5) {
      direction = "down";
      text = "ลดลงอย่างต่อเนื่อง";
    } else if (slope < -0.05) {
      direction = "down";
      text = "ลดลงเล็กน้อย";
    }
    return { slope, direction, text };
  }, [byDate]);

  // --- UI pieces -----------------------------------------------------------
  const FilePicker = () => {
    const [isDragging, setIsDragging] = useState(false);

    const handleDragOver = (e) => {
      e.preventDefault();
      setIsDragging(true);
    };

    const handleDragLeave = (e) => {
      e.preventDefault();
      setIsDragging(false);
    };

    const handleDrop = (e) => {
      e.preventDefault();
      setIsDragging(false);
      if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
        handleFile(e.dataTransfer.files[0]);
        e.dataTransfer.clearData();
      }
    };
    
    return (
      <div
        className={`relative w-full rounded-lg border-2 border-dashed ${isDragging ? 'border-blue-500 bg-blue-50' : 'border-slate-300 bg-white'} transition-all duration-300 p-6 text-center cursor-pointer`}
        onDragOver={handleDragOver}
        onDragLeave={handleDragLeave}
        onDrop={handleDrop}
        onClick={() => fileRef.current?.click()}
      >
        <div className="flex flex-col items-center justify-center space-y-2">
          <ArrowDownToLine className={`w-8 h-8 ${isDragging ? 'text-blue-500' : 'text-slate-400'} transition-colors`}/>
          <div className="text-sm font-medium text-slate-700">
            {isDragging ? "วางไฟล์ที่นี่" : "คลิกเพื่อเลือกไฟล์ หรือลากไฟล์มาวาง"}
          </div>
          <div className="text-xs text-slate-500">
            รองรับไฟล์ .csv, .xls, .xlsx
          </div>
        </div>
        <input type="file" accept=".csv,.xls,.xlsx" ref={fileRef}
               onChange={(e) => handleFile(e.target.files?.[0])}
               className="hidden"
        />
      </div>
    );
  };

  const Mapping = () => (
    <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
      {Object.entries({
        netCommission: "คอลัมน์: ค่าคอมมิชชั่นสุทธิ(฿)",
        overallOrderCommission: "คอลัมน์: มูลค่าซื้อ(฿)",
        orderStatus: "คอลัมน์: สถานะการสั่งซื้อ",
        orderTime: "คอลัมน์: เวลาที่สั่งซื้อ",
        productName: "คอลัมน์: ชื่อรายการสินค้า",
      }).map(([k, label]) => (
        <div key={k} className="space-y-2">
          <Label className="text-sm font-medium text-slate-700">{label}</Label>
          <Input list={`list-${k}`} value={map[k]}
                 onChange={(e) => setMap({ ...map, [k]: e.target.value })}
                 className="rounded-lg border-blue-200 bg-blue-50 focus-visible:ring-blue-500" />
          <datalist id={`list-${k}`}>
            {rawRows[0] && Object.keys(rawRows[0]).map((c) => (
              <option key={c} value={c}>{c}</option>
            ))}
          </datalist>
        </div>
      ))}
      <div className="col-span-1 md:col-span-3">
        <Label className="text-sm font-medium text-slate-700">คอลัมน์ Sub_id (เลือกได้หลายตัว จะดึงค่าที่ไม่ว่างอันแรก)</Label>
        <div className="grid grid-cols-2 md:grid-cols-5 gap-2 mt-2">
          {map.subIds.map((v, i) => (
            <Input key={i} list={`list-sub-${i}`} value={v}
                   onChange={(e) => {
                     const copy = [...map.subIds];
                     copy[i] = e.target.value; setMap({ ...map, subIds: copy });
                   }}
                   className="rounded-lg border-blue-200 bg-blue-50 focus-visible:ring-blue-500" />
          ))}
        </div>
      </div>
    </div>
  );

  const SubIdSpendCard = ({ subId, commission, profit, roi, initialAdSpend, initialOtherSpend, onUpdateSpend }) => {
    const [adSpend, setAdSpend] = useState(initialAdSpend);
    const [otherSpend, setOtherSpend] = useState(initialOtherSpend);

    useEffect(() => {
      setAdSpend(initialAdSpend);
      setOtherSpend(initialOtherSpend);
    }, [initialAdSpend, initialOtherSpend]);

    const handleBlur = () => {
      onUpdateSpend(subId, adSpend, otherSpend);
    };

    return (
      <Card className="shadow-lg rounded-xl transition-all duration-300 hover:shadow-2xl">
        <CardContent className="p-4 space-y-3">
          <div className="flex items-center justify-between">
            <div className="font-semibold text-lg">{subId}</div>
            <Badge variant="secondary" className="rounded-full bg-blue-100 text-blue-800 font-semibold px-3 py-1">{prettyBaht(commission)}</Badge>
          </div>
          <div className="grid grid-cols-2 gap-3">
            <div>
              <Label className="text-xs text-slate-500">ค่าแอด (฿)</Label>
              <input
                type="text"
                className="w-full rounded-lg border border-slate-200 bg-white px-2 py-1 text-sm focus:outline-none focus:ring-2 focus:ring-blue-300"
                placeholder="0"
                value={adSpend}
                onChange={(e) => setAdSpend(e.target.value)}
                onBlur={handleBlur}
              />
            </div>
            <div>
              <Label className="text-xs text-slate-500">ค่าอื่นๆ (฿)</Label>
              <input
                type="text"
                className="w-full rounded-lg border border-slate-200 bg-white px-2 py-1 text-sm focus:outline-none focus:ring-2 focus:ring-blue-300"
                placeholder="0"
                value={otherSpend}
                onChange={(e) => setOtherSpend(e.target.value)}
                onBlur={handleBlur}
              />
            </div>
          </div>
          <div className="flex items-center justify-between text-sm pt-1 font-semibold">
            <div className="flex items-center gap-1">
              <DollarSign className="w-4 h-4 text-green-500"/>
              กำไร:{" "}
              <span className={profit >= 0 ? "text-green-600" : "text-red-600"}>
                {prettyBaht(profit)}
              </span>
            </div>
            <div className="flex items-center gap-1">
              <PieChart className="w-4 h-4 text-blue-500"/> ROI:{" "}
              {roi === null ? "—" : <span className={roi >= 0 ? "text-green-600" : "text-red-600"}>{`${(roi * 100).toFixed(0)}%`}</span>}
            </div>
          </div>
        </CardContent>
      </Card>
    );
  };

  const handleUpdateSpend = (subId, ad, other) => {
    setSpendBySub(s => ({
      ...s,
      [subId]: { ad: toNumber(ad), other: toNumber(other) }
    }));
  };

  // New component to manage the total ad spend input state locally
  // This prevents the parent component from re-rendering on every keystroke, fixing the focus issue.
  const TotalAdSpendInput = ({ value, onChange }) => {
    const [localValue, setLocalValue] = useState(value);

    // Sync local state with prop when parent state changes (e.g., on reset)
    useEffect(() => {
      setLocalValue(value);
    }, [value]);

    const handleBlur = () => {
      onChange(localValue);
    };

    return (
      <Input
        type="text"
        placeholder="กรอกค่าใช้จ่ายค่าแอดรวมทั้งหมดที่นี่"
        value={localValue}
        onChange={(e) => setLocalValue(e.target.value)}
        onBlur={handleBlur}
        className="rounded-lg border-blue-200 bg-blue-50 focus-visible:ring-blue-500"
      />
    );
  };
  
  const SpendEditor = () => (
    <div className="space-y-4">
      <div className="space-y-2">
        <Label className="text-sm font-medium text-slate-700">ค่าแอดรวมทั้งหมด (฿)</Label>
        <TotalAdSpendInput value={totalAdSpend} onChange={setTotalAdSpend} />
        <p className="text-xs text-slate-500 mt-1">หากกรอกค่านี้ ระบบจะใช้ยอดนี้เป็นยอดค่าใช้จ่ายรวม และจะไม่คำนวณยอดรวมจาก SubID แต่ละตัว</p>
      </div>

      <div className="space-y-3">
        <div className="text-sm text-muted-foreground">
          กรอกค่าใช้จ่ายราย SubID (สำหรับรายละเอียด)
        </div>
        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-3">
          {bySubId.map((r) => (
            <SubIdSpendCard
              key={r.subid}
              subId={r.subid}
              commission={r.commission}
              profit={r.profit}
              roi={r.roi}
              initialAdSpend={spendBySub[r.subid]?.ad ?? ""}
              initialOtherSpend={spendBySub[r.subid]?.other ?? ""}
              onUpdateSpend={handleUpdateSpend}
            />
          ))}
        </div>
      </div>
    </div>
  );

  const Insights = () => {
    // New calculations for average daily commission and number of days
    const avgDailyCommission = byDate.length > 0 ? kpis.totalCommission / byDate.length : 0;
    const numberOfDays = byDate.length;

    const roiColor = totalRoi === null ? "text-slate-500" :
                     totalRoi > 0.35 ? "text-green-600" :
                     totalRoi >= 0 ? "text-yellow-600" : "text-red-600";
    
    // Dynamic recommendations based on data
    const recommendations = useMemo(() => {
      const recs = [];
      
      // Recommendation 1: Overall Trend
      const trendDir = trend.direction;
      const trendText = trend.text;
      const trendIconColor = trendDir === "up" ? "text-green-500" : trendDir === "down" ? "text-red-500" : "text-slate-500";
      recs.push({
        text: `ค่าคอมมิชชั่นรวมของคุณมีแนวโน้ม <span class="font-bold ${trendIconColor}">${trendText}</span>. ควรติดตามเพื่อดูผลกระทบของกิจกรรมล่าสุด`,
        icon: trendDir === "up" ? <TrendingUp className="w-5 h-5"/> : trendDir === "down" ? <TrendingDown className="w-5 h-5"/> : <ListTree className="w-5 h-5"/>,
      });

      // --- New ROI-based recommendations logic ---
      const hasCosts = totalSpend > 0;
      if (hasCosts) {
        if (totalRoi >= 0.6) {
          recs.push({
            text: `เยี่ยมมาก! ROI รวมของคุณอยู่ในระดับ **สูง** (${prettyPercent(totalRoi)}) ซึ่งแสดงว่ากลยุทธ์ของคุณมาถูกทางแล้ว.`,
            icon: <Sparkles className="w-5 h-5 text-yellow-500"/>,
          });
          recs.push({
            text: `แนะนำให้พิจารณาเพิ่มงบประมาณและขยายสเกลแคมเปญที่ทำกำไรได้ดีที่สุด เพื่อเติบโตไปอีกขั้น.`,
            icon: <Lightbulb className="w-5 h-5 text-yellow-500"/>,
          });
        } else if (totalRoi >= 0.4) {
          recs.push({
            text: `ROI รวมของคุณอยู่ในระดับ **กลาง** (${prettyPercent(totalRoi)}). แม้จะทำกำไรได้ดี แต่ยังสามารถเพิ่มประสิทธิภาพได้อีก.`,
            icon: <Percent className="w-5 h-5 text-blue-500"/>,
          });
          recs.push({
            text: `ลองพิจารณาเพิ่มงบประมาณในแคมเปญที่ทำกำไรสูงสุด หรือทดสอบโฆษณาในรูปแบบใหม่ๆ เพื่อหาช่องทางที่ทำกำไรได้ดีขึ้น.`,
            icon: <Lightbulb className="w-5 h-5 text-yellow-500"/>,
          });
        } else if (totalRoi >= 0 && totalRoi < 0.4) {
          recs.push({
            text: `ROI รวมของคุณค่อนข้าง **ต่ำ** (${prettyPercent(totalRoi)}). แนะนำให้ทบทวนกลยุทธ์โดยรวม`,
            icon: <TriangleAlert className="w-5 h-5 text-red-500"/>,
          });
          recs.push({
            text: `ตรวจสอบกลุ่มเป้าหมาย, ปรับปรุงคุณภาพคอนเทนต์, หรือพิจารณาเปลี่ยนสินค้าที่คุณโปรโมทเพื่อเพิ่มประสิทธิภาพ.`,
            icon: <Lightbulb className="w-5 h-5 text-yellow-500"/>,
          });
        } else { // totalRoi < 0
          recs.push({
            text: `คุณกำลังขาดทุน! ROI รวมของคุณติดลบ (${prettyPercent(totalRoi)}).`,
            icon: <TriangleAlert className="w-5 h-5 text-red-500"/>,
          });
          recs.push({
            text: `แนะนำให้หยุดแคมเปญที่ขาดทุน, วิเคราะห์สาเหตุ, และปรับปรุงอย่างเร่งด่วน.`,
            icon: <Lightbulb className="w-5 h-5 text-yellow-500"/>,
          });
        }
      }

      // Recommendation for top SubIDs (remains the same as it's a good insight)
      const profitablePerformers = bySubId.filter(s => s.profit > 0).sort((a, b) => b.profit - a.profit);
      const top3Performers = profitablePerformers.slice(0, 3);
      if (top3Performers.length > 0) {
        const topSubIDsList = top3Performers.map(t => `<span class="font-bold">${t.subid}</span>`).join(', ');
        recs.push({
          text: `SubID ที่ทำกำไรสูงสุดคือ ${topSubIDsList}. ควรพิจารณาเพิ่มงบประมาณสำหรับ SubID เหล่านี้เพื่อขยายผลให้ดียิ่งขึ้น.`,
          icon: <DollarSign className="w-5 h-5 text-green-500"/>,
        });
      }

      // Default message if no specific recommendations are available
      if (recs.length === 1 && recs[0].text.includes("แนวโน้ม")) {
        recs.push({
          text: "โปรดกรอกค่าใช้จ่ายเพื่อรับคำแนะนำที่ละเอียดขึ้น",
          icon: <FileText className="w-5 h-5 text-slate-500"/>,
        });
      }

      return recs;
    }, [bySubId, trend, totalRoi, totalSpend]);
                     
    return (
      <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
        <Card className="shadow-lg rounded-xl transition-all duration-300 hover:shadow-2xl border-none bg-white">
          <CardContent className="p-6 space-y-4">
            <div className="flex items-center gap-3 text-2xl font-bold text-slate-800">
              <Sparkles className="w-8 h-8 text-blue-500" />
              สรุปภาพรวม
            </div>
            <ul className="space-y-3 text-sm text-slate-700">
              <li>
                <span className="font-semibold text-base">ค่าคอมมิชชั่นรวม:</span>{" "}
                <span className="text-blue-600 font-bold">{prettyBaht(kpis.totalCommission)}</span>
                <span className="text-slate-500 ml-1">จาก {kpis.totalOrders} ออเดอร์</span>
              </li>
              {/* Added new metrics as requested */}
              <li>
                <span className="font-semibold text-base">เฉลี่ยค่าคอมต่อวัน:</span>{" "}
                <span className="text-green-600 font-bold">{prettyBaht(avgDailyCommission)}</span>
              </li>
              <li>
                <span className="font-semibold text-base">จำนวนวันในรายงาน:</span>{" "}
                <span className="text-blue-600 font-bold">{numberOfDays} วัน</span>
              </li>
              {/* Added Net Profit */}
              <li>
                <span className="font-semibold text-base">กำไรสุทธิ:</span>{" "}
                <span className={totalProfit >= 0 ? "text-green-600 font-bold" : "text-red-600 font-bold"}>
                  {prettyBaht(totalProfit)}
                </span>
              </li>
              {/* Added Total ROI with color coding */}
              <li>
                <span className="font-semibold text-base">ROI สุทธิ:</span>{" "}
                <span className={`font-bold ${roiColor}`}>
                  {totalRoi === null ? "—" : prettyPercent(totalRoi)}
                </span>
              </li>
            </ul>
          </CardContent>
        </Card>

        <Card className="shadow-lg rounded-xl transition-all duration-300 hover:shadow-2xl border-none bg-white">
          <CardContent className="p-6 space-y-4">
            <div className="flex items-center gap-3 text-2xl font-bold text-slate-800">
              <Lightbulb className="w-8 h-8 text-yellow-500" />
              คำแนะนำ
            </div>
            <ul className="list-disc pl-5 space-y-2 text-sm text-slate-700">
              {recommendations.map((rec, i) => (
                <li key={i} className="flex items-start gap-2">
                  <span className="flex-shrink-0 w-5 h-5 mt-1 text-yellow-500">{rec.icon}</span>
                  <span dangerouslySetInnerHTML={{ __html: rec.text }} />
                </li>
              ))}
            </ul>
          </CardContent>
        </Card>
      </div>
    );
  };

  const Summary = () => {
    // Determine the color for the ROI card based on the totalRoi value
    const roiCardBg = totalRoi > 0.35 ? "bg-green-100 border-2 border-green-300" :
                      totalRoi >= 0 ? "bg-yellow-100 border-2 border-yellow-300" :
                      "bg-red-100 border-2 border-red-300";

    const roiCardText = totalRoi > 0.35 ? "text-green-800" :
                        totalRoi >= 0 ? "text-yellow-800" :
                        "text-red-800";

    const roiCardValueText = totalRoi > 0.35 ? "text-green-900" :
                             totalRoi >= 0 ? "text-yellow-900" :
                             "text-red-900";

    return (
      <div className="space-y-4">
        <Card className="shadow-lg rounded-xl border-none">
          <CardContent className="p-6 space-y-4">
            <div className="flex items-center gap-3 text-2xl font-bold text-slate-800">
              <Calculator className="w-8 h-8 text-green-500" />
              สรุปยอดสุทธิ
            </div>
            <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-4">
              <Card className="bg-green-100 border-2 border-green-300"><CardContent className="p-4"><div className="text-xs text-green-800 font-medium">ค่าคอมมิชชั่นรวม</div><div className="text-2xl font-bold text-green-900">{prettyBaht(kpis.totalCommission)}</div></CardContent></Card>
              <Card className="bg-red-100 border-2 border-red-300"><CardContent className="p-4"><div className="text-xs text-red-800 font-medium">ค่าใช้จ่ายรวม</div><div className="text-2xl font-bold text-red-900">{prettyBaht(totalSpend)}</div></CardContent></Card>
              <Card className="bg-blue-100 border-2 border-blue-300"><CardContent className="p-4"><div className="text-xs text-blue-800 font-medium">กำไรสุทธิ</div><div className="text-2xl font-bold text-blue-900">{prettyBaht(totalProfit)}</div></CardContent></Card>
              {/* Added new card for Total ROI */}
              <Card className={`${roiCardBg}`}><CardContent className="p-4"><div className={`text-xs ${roiCardText} font-medium`}>ROI สุทธิ</div><div className={`text-2xl font-bold ${roiCardValueText}`}>{totalRoi === null ? "—" : prettyPercent(totalRoi)}</div></CardContent></Card>
            </div>
            <div className="text-sm mt-4 p-4 rounded-lg bg-blue-50 border-l-4 border-blue-200 text-slate-700">
              <p>
                <span className="font-semibold">หมายเหตุ:</span> หากกรอกค่าแอดรวมไว้ ระบบจะใช้ค่านั้นในการคำนวณกำไรสุทธิ หากไม่ได้กรอกจะใช้ยอดรวมจากค่าใช้จ่ายราย SubID แทน
              </p>
            </div>
          </CardContent>
        </Card>
      </div>
    );
  };

  const KpiSection = () => {
    return (
      <div className="space-y-4">
        {dateRange && (
          <div className="flex items-center justify-center p-2 bg-white rounded-xl shadow-lg border border-slate-200">
            <div className="text-xs font-medium text-slate-500 mr-2">ช่วงเวลาของข้อมูล:</div>
            <div className="text-sm font-semibold text-blue-600">{dateRange}</div>
          </div>
        )}
        <div className="grid grid-cols-2 md:grid-cols-4 gap-4">
          <Card className="shadow-lg rounded-xl transition-all hover:scale-105"><CardContent className="p-4"><div className="text-xs text-blue-600 font-medium">ค่าคอมรวม</div><div className="text-2xl font-bold">{prettyBaht(kpis.totalCommission)}</div></CardContent></Card>
          <Card className="shadow-lg rounded-xl transition-all hover:scale-105"><CardContent className="p-4"><div className="text-xs text-blue-600 font-medium">ยอดขายรวม (GMV)</div><div className="text-2xl font-bold">{prettyBaht(kpis.totalGMV)}</div></CardContent></Card>
          <Card className="shadow-lg rounded-xl transition-all hover:scale-105"><CardContent className="p-4"><div className="text-xs text-blue-600 font-medium">จำนวนออเดอร์</div><div className="text-2xl font-bold">{pretty(kpis.totalOrders)}</div></CardContent></Card>
          <Card className="shadow-lg rounded-xl transition-all hover:scale-105"><CardContent className="p-4"><div className="text-xs text-blue-600 font-medium">คอมฯ เฉลี่ย/ออเดอร์</div><div className="text-2xl font-bold">{prettyBaht(kpis.avgPerOrder)}</div></CardContent></Card>
          <Card className="shadow-lg rounded-xl transition-all hover:scale-105"><CardContent className="p-4"><div className="text-xs text-blue-600 font-medium">เฉลี่ย % ค่าคอม</div><div className="text-2xl font-bold">{prettyPercent(kpis.avgCommissionRate)}</div></CardContent></Card>
          <Card className="shadow-lg rounded-xl transition-all hover:scale-105"><CardContent className="p-4"><div className="text-xs text-blue-600 font-medium">รอดำเนินการ</div><div className="text-2xl font-bold">{pretty(kpis.pending)}</div></CardContent></Card>
          <Card className="shadow-lg rounded-xl transition-all hover:scale-105"><CardContent className="p-4"><div className="text-xs text-blue-600 font-medium">สำเร็จ</div><div className="text-2xl font-bold">{pretty(kpis.approved)}</div></CardContent></Card>
          <Card className="shadow-lg rounded-xl transition-all hover:scale-105"><CardContent className="p-4"><div className="text-xs text-blue-600 font-medium">ยกเลิก/ปฏิเสธ</div><div className="text-2xl font-bold">{pretty(kpis.rejected)}</div></CardContent></Card>
        </div>
      </div>
    );
  };

  if (!isScriptsLoaded) {
    return (
      <div className="min-h-screen p-6 md:p-10 bg-gradient-to-b from-blue-50 to-indigo-100 flex items-center justify-center font-sans text-slate-800">
        <div className="flex flex-col items-center space-y-4">
          <Loader2 className="w-10 h-10 animate-spin text-blue-500" />
          <div className="text-center text-lg font-medium">กำลังโหลดเครื่องมือ...</div>
          <div className="text-sm text-center text-slate-500">
            โปรดรอสักครู่ขณะที่กำลังโหลดไฟล์เพื่อประมวลผล.
          </div>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen p-6 md:p-10 bg-gradient-to-b from-blue-50 to-indigo-100 font-sans text-slate-800">
      <div className="max-w-7xl mx-auto space-y-6">
        <div className="flex items-center justify-between gap-3 flex-wrap">
          <div>
            <h1 className="text-3xl md:text-4xl font-extrabold tracking-tight text-slate-900">Affiliate Dashboard</h1>
            <p className="text-sm md:text-base text-slate-600 mt-1">อัพโหลดไฟล์รายงานจาก Shopee Affiliate (.csv/.xlsx) เพื่อคำนวณกำไร & ROI ตาม SubID</p>
          </div>
          <div className="flex items-center gap-2">
            <Button variant="secondary" className="rounded-lg gap-2 text-slate-600 hover:text-blue-500 hover:bg-blue-50 transition-colors" onClick={() => {
              setRawRows([]); setSpendBySub({}); setFilterStatus("ทั้งหมด"); setMap(DEFAULT_KEYS); setTotalAdSpend("");
            }}>
              รีเซ็ต
            </Button>
          </div>
        </div>

        <Card className="shadow-2xl rounded-xl border-none">
          <CardContent className="p-5 space-y-4">
            <div className="space-y-2">
              <Label className="text-sm font-medium text-slate-700">ไฟล์รายงาน (.csv, .xls, .xlsx)</Label>
              <FilePicker />
            </div>
            
            {rawRows.length > 0 && (
              <Tabs defaultValue="sub" className="w-full">
                <TabsList className="grid grid-cols-3 md:grid-cols-6 w-full bg-blue-100 rounded-lg p-1">
                  <TabsTrigger value="kpi" className="data-[state=active]:bg-white data-[state=active]:shadow-lg data-[state=active]:text-blue-600 rounded-md transition-all">สรุปตัวชี้วัด</TabsTrigger>
                  <TabsTrigger value="sub" className="data-[state=active]:bg-white data-[state=active]:shadow-lg data-[state=active]:text-blue-600 rounded-md transition-all">SubID & ค่าใช้จ่าย</TabsTrigger>
                  <TabsTrigger value="summary" className="data-[state=active]:bg-white data-[state=active]:shadow-lg data-[state=active]:text-blue-600 rounded-md transition-all">สรุปยอดสุทธิ</TabsTrigger>
                  <TabsTrigger value="chart" className="data-[state=active]:bg-white data-[state=active]:shadow-lg data-[state=active]:text-blue-600 rounded-md transition-all">กราฟ</TabsTrigger>
                  <TabsTrigger value="map" className="data-[state=active]:bg-white data-[state=active]:shadow-lg data-[state=active]:text-blue-600 rounded-md transition-all">ตั้งค่าคอลัมน์</TabsTrigger>
                  <TabsTrigger value="insight" className="data-[state=active]:bg-white data-[state=active]:shadow-lg data-[state=active]:text-blue-600 rounded-md transition-all">อินไซต์</TabsTrigger>
                </TabsList>

                <TabsContent value="map" className="pt-4">
                  <Mapping />
                </TabsContent>

                <TabsContent value="kpi" className="pt-4">
                  <KpiSection />
                </TabsContent>

                <TabsContent value="sub" className="pt-4">
                  <SpendEditor />
                  <div className="mt-4">
                    <ResponsiveContainer width="100%" height={320}>
                      <BarChart data={bySubId}>
                        <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0"/>
                        <XAxis dataKey="subid" interval={0} angle={-15} textAnchor="end" height={70} stroke="#475569" />
                        <YAxis stroke="#475569"/>
                        <Tooltip formatter={(v) => prettyBaht(v)} />
                        <Legend />
                        <Bar dataKey="commission" name="ค่าคอม" fill="#60a5fa" />
                        <Bar dataKey="spend" name="ค่าใช้จ่าย" fill="#f87171" />
                        <Bar dataKey="profit" name="กำไร" fill="#22c55e" />
                      </BarChart>
                    </ResponsiveContainer>
                  </div>
                </TabsContent>
                
                <TabsContent value="summary" className="pt-4">
                  <Summary />
                </TabsContent>

                <TabsContent value="chart" className="pt-4">
                  <Card className="shadow-lg rounded-xl">
                    <CardContent className="p-4">
                      <div className="text-sm mb-2 text-blue-600 font-medium">แนวโน้มค่าคอมตามวันที่สั่งซื้อ</div>
                      <ResponsiveContainer width="100%" height={360}>
                        <LineChart data={byDate}>
                          <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0"/>
                          <XAxis dataKey="date" stroke="#475569"/>
                          <YAxis stroke="#475569"/>
                          <Tooltip formatter={(v) => prettyBaht(v)} />
                          <Line type="monotone" dataKey="value" name="ค่าคอมรวม/วัน" dot={false} stroke="#8b5cf6" strokeWidth={2}/>
                        </LineChart>
                      </ResponsiveContainer>
                    </CardContent>
                  </Card>
                </TabsContent>

                <TabsContent value="insight" className="pt-4">
                  <Insights/>
                </TabsContent>
              </Tabs>
            )}
          </CardContent>
        </Card>

        {!rawRows.length && (
          <Card className="shadow-lg rounded-xl border-none">
            <CardContent className="p-8 text-center space-y-3">
              <FileSpreadsheet className="w-12 h-12 mx-auto text-blue-500"/>
              <div className="text-xl font-bold text-slate-800">อัพโหลดไฟล์รายงานเพื่อเริ่มต้น</div>
              <p className="text-sm text-slate-500">รองรับไฟล์ CSV/Excel จากหน้า Shopee Affiliate & สามารถปรับคอลัมน์ได้หากชื่อไม่ตรง</p>
            </CardContent>
          </Card>
        )}
      </div>
    </div>
  );
}
