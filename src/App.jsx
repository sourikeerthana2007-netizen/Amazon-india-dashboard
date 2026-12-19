
import { useEffect, useMemo, useState } from "react";
import * as XLSX from "xlsx";
import {
  BarChart, Bar, LineChart, Line, AreaChart, Area,
  PieChart, Pie, Cell, XAxis, YAxis, CartesianGrid,
  Tooltip, ResponsiveContainer, Legend
} from "recharts";
import {
  LayoutDashboard, IndianRupee, ShoppingCart, Package,
  TrendingUp, RefreshCw, Truck, MapPin, CreditCard,
  AlertCircle, CalendarDays
} from "lucide-react";
import "./App.css";

const money = (value) =>
  new Intl.NumberFormat("en-IN", {
    style: "currency",
    currency: "INR",
    maximumFractionDigits: 0,
    notation: "compact",
  }).format(value || 0);

const number = (value) =>
  new Intl.NumberFormat("en-IN").format(value || 0);

const COLORS = ["#315b85", "#6689ad", "#91a9bf", "#b5c5d3", "#d5dee6"];

function App() {
  const [orders, setOrders] = useState([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState("");
  const [selectedYear, setSelectedYear] = useState("All");
  const [selectedCategory, setSelectedCategory] = useState("All");

  useEffect(() => {
    async function loadData() {
      try {
        const response = await fetch("/Amazon Sales Data India.xlsx");
        if (!response.ok) throw new Error("Dataset could not be loaded.");

        const buffer = await response.arrayBuffer();
        const workbook = XLSX.read(buffer, { type: "array" });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(sheet);

        setOrders(rows);
      } catch (err) {
        setError(err.message);
      } finally {
        setLoading(false);
      }
    }
    loadData();
  }, []);

  const years = useMemo(
    () => [...new Set(orders.map((o) => String(o.Order_Date).slice(0, 4)))].sort(),
    [orders]
  );

  const filtered = useMemo(
    () =>
      orders.filter((o) => {
        const yearMatch =
          selectedYear === "All" ||
          String(o.Order_Date).startsWith(selectedYear);
        const categoryMatch =
          selectedCategory === "All" ||
          o.Category === selectedCategory;
        return yearMatch && categoryMatch;
      }),
    [orders, selectedYear, selectedCategory]
  );

  const stats = useMemo(() => {
    const totalSales = filtered.reduce((s, o) => s + Number(o.Total_Sales_INR || 0), 0);
    const totalProfit = filtered.reduce((s, o) => s + Number(o.Profit_INR || 0), 0);
    const totalOrders = new Set(filtered.map((o) => o.Order_ID)).size;
    const units = filtered.reduce((s, o) => s + Number(o.Quantity || 0), 0);
    const returned = filtered.filter((o) => o.Order_Status === "Returned").length;
    const cancelled = filtered.filter((o) => o.Order_Status === "Cancelled").length;

    return {
      totalSales,
      totalProfit,
      totalOrders,
      units,
      averageOrder: totalOrders ? totalSales / totalOrders : 0,
      margin: totalSales ? (totalProfit / totalSales) * 100 : 0,
      returnRate: filtered.length ? (returned / filtered.length) * 100 : 0,
      cancellationRate: filtered.length ? (cancelled / filtered.length) * 100 : 0,
    };
  }, [filtered]);

  const monthlyData = useMemo(() => {
    const grouped = {};
    filtered.forEach((o) => {
      const month = String(o.Order_Date).slice(0, 7);
      if (!grouped[month]) grouped[month] = { month, sales: 0, profit: 0 };
      grouped[month].sales += Number(o.Total_Sales_INR || 0);
      grouped[month].profit += Number(o.Profit_INR || 0);
    });
    return Object.values(grouped).sort((a, b) => a.month.localeCompare(b.month));
  }, [filtered]);

  const categoryData = useMemo(() => {
    const grouped = {};
    filtered.forEach((o) => {
      if (!grouped[o.Category]) grouped[o.Category] = { category: o.Category, sales: 0, profit: 0, units: 0 };
      grouped[o.Category].sales += Number(o.Total_Sales_INR || 0);
      grouped[o.Category].profit += Number(o.Profit_INR || 0);
      grouped[o.Category].units += Number(o.Quantity || 0);
    });
    return Object.values(grouped).sort((a, b) => b.sales - a.sales);
  }, [filtered]);

  const topProducts = useMemo(() => {
    const grouped = {};
    filtered.forEach((o) => {
      if (!grouped[o.Product]) grouped[o.Product] = { product: o.Product, sales: 0 };
      grouped[o.Product].sales += Number(o.Total_Sales_INR || 0);
    });
    return Object.values(grouped).sort((a, b) => b.sales - a.sales).slice(0, 10);
  }, [filtered]);

  const statusData = useMemo(() => {
    const statuses = ["Delivered", "Shipped", "Returned", "Cancelled"];
    return statuses.map((status) => ({
      status,
      orders: filtered.filter((o) => o.Order_Status === status).length,
    }));
  }, [filtered]);



  const categoryStatusData = useMemo(() => {
    const grouped = {};

    filtered.forEach((o) => {
      const key = o.Category;

      if (!grouped[key]) {
        grouped[key] = {
          category: key,
          returned: 0,
          cancelled: 0,
        };
      }

      if (o.Order_Status === "Returned") {
        grouped[key].returned += 1;
      }

      if (o.Order_Status === "Cancelled") {
        grouped[key].cancelled += 1;
      }
    });

    return Object.values(grouped).sort(
      (a, b) => (b.returned + b.cancelled) - (a.returned + a.cancelled)
    );
  }, [filtered]);


  const paymentData = useMemo(() => {
    const grouped = {};
    filtered.forEach((o) => {
      const key = o.Payment_Method;
      if (!grouped[key]) grouped[key] = { method: key, sales: 0, profit: 0 };
      grouped[key].sales += Number(o.Total_Sales_INR || 0);
      grouped[key].profit += Number(o.Profit_INR || 0);
    });
    return Object.values(grouped).sort((a, b) => b.sales - a.sales);
  }, [filtered]);

  const fulfilmentData = useMemo(() => {
    const grouped = {};
    filtered.forEach((o) => {
      const key = o.Fulfillment;
      if (!grouped[key]) grouped[key] = { method: key, sales: 0, profit: 0 };
      grouped[key].sales += Number(o.Total_Sales_INR || 0);
      grouped[key].profit += Number(o.Profit_INR || 0);
    });
    return Object.values(grouped);
  }, [filtered]);

  const stateData = useMemo(() => {
    const grouped = {};
    filtered.forEach((o) => {
      const key = o.Ship_State;
      if (!grouped[key]) grouped[key] = { state: key, sales: 0, profit: 0, orders: 0 };
      grouped[key].sales += Number(o.Total_Sales_INR || 0);
      grouped[key].profit += Number(o.Profit_INR || 0);
      grouped[key].orders += 1;
    });
    return Object.values(grouped).sort((a, b) => b.sales - a.sales);
  }, [filtered]);

  if (loading) {
    return <div className="loading-screen">Loading Amazon India sales data...</div>;
  }

  if (error) {
    return <div className="loading-screen error-message">{error} Check that the Excel file is inside the public folder.</div>;
  }

  return (
    <div className="dashboard">
      <aside className="sidebar">
        <div className="brand">
          <div className="brand-mark">A</div>
          <div>
            <strong>AMAZON INDIA</strong>
            <span>BUSINESS INTELLIGENCE</span>
          </div>
        </div>

        <div className="side-label">WORKSPACE</div>
        <div className="nav-item active"><LayoutDashboard size={18} /> Dashboard Overview</div>
        <div className="side-label">REPORT SECTIONS</div>
        <a href="#performance" className="nav-item"><TrendingUp size={18} /> Sales & Profit</a>
        <a href="#products" className="nav-item"><Package size={18} /> Products</a>
        <a href="#orders" className="nav-item"><ShoppingCart size={18} /> Order Status</a>
        <a href="#operations" className="nav-item"><Truck size={18} /> Operations</a>
        <div className="sidebar-footer">
          <span className="status-dot" /> Dataset connected
          <small>Amazon India · 2024–2026</small>
        </div>
      </aside>

      <main className="main-content">
        <header className="topbar">
          <div>
            <div className="breadcrumb">Business Intelligence / Overview</div>
            <h1>Amazon India Dashboard</h1>
            <p>Sales, profitability and operational performance</p>
          </div>
          <div className="filters">
            <label><CalendarDays size={15} />
              <select value={selectedYear} onChange={(e) => setSelectedYear(e.target.value)}>
                <option value="All">All years</option>
                {years.map((year) => <option key={year} value={year}>{year}</option>)}
              </select>
            </label>
            <select value={selectedCategory} onChange={(e) => setSelectedCategory(e.target.value)}>
              <option value="All">All categories</option>
              {categoryData.map((item) => <option key={item.category} value={item.category}>{item.category}</option>)}
            </select>
          </div>
        </header>

        <div className="content-body">
          <div className="section-heading">
            <div><h2>Performance Overview</h2><p>Key business metrics for the selected period</p></div>
            <span className="updated-label"><RefreshCw size={13} /> Live dataset view</span>
          </div>

          <div className="kpi-grid">
            <KPI icon={<IndianRupee />} label="Total Sales" value={money(stats.totalSales)} note="Gross sales value" />
            <KPI icon={<TrendingUp />} label="Total Profit" value={money(stats.totalProfit)} note={`${stats.margin.toFixed(1)}% profit margin`} />
            <KPI icon={<ShoppingCart />} label="Total Orders" value={number(stats.totalOrders)} note="Unique order IDs" />
            <KPI icon={<Package />} label="Units Sold" value={number(stats.units)} note="Total quantity" />
            <KPI icon={<CreditCard />} label="Average Order Value" value={money(stats.averageOrder)} note="Sales per order" />
            <KPI icon={<RefreshCw />} label="Return Rate" value={`${stats.returnRate.toFixed(1)}%`} note={`${stats.cancellationRate.toFixed(1)}% cancellation rate`} />
          </div>

          <section id="performance">
            <SectionTitle number="01" title="Overall Sales & Profit Performance" subtitle="Track revenue generation and profitability over time" />
            <div className="chart-grid two-columns">
              <ChartCard title="Monthly Sales & Profit Trend" subtitle="Monthly financial performance">
                <ResponsiveContainer width="100%" height={300}>
                  <AreaChart data={monthlyData}>
                    <CartesianGrid strokeDasharray="3 3" vertical={false} />
                    <XAxis dataKey="month" tick={{ fontSize: 11 }} />
                    <YAxis tickFormatter={(v) => `₹${(v / 100000).toFixed(0)}L`} tick={{ fontSize: 11 }} />
                    <Tooltip formatter={(v) => money(v)} />
                    <Legend />
                    <Area type="monotone" dataKey="sales" name="Sales" stroke="#315b85" fill="#315b85" fillOpacity={0.12} strokeWidth={2} />
                    <Area type="monotone" dataKey="profit" name="Profit" stroke="#7896ad" fill="#7896ad" fillOpacity={0.15} strokeWidth={2} />
                  </AreaChart>
                </ResponsiveContainer>
              </ChartCard>
              <ChartCard title="Category-wise Sales" subtitle="Revenue contribution by category">
                <ResponsiveContainer width="100%" height={300}>
                  <PieChart>
                    <Pie data={categoryData} dataKey="sales" nameKey="category" innerRadius={68} outerRadius={85} paddingAngle={3}>
                      {categoryData.map((entry, i) => <Cell key={entry.category} fill={COLORS[i % COLORS.length]} />)}
                    </Pie>
                    <Tooltip formatter={(v) => money(v)} />
                    <Legend
                    layout="vertical"
                    align="right"
                    verticalAlign="middle"
                    wrapperStyle={{ fontSize: "11px", lineHeight: "24px" }} />
                  </PieChart>
                </ResponsiveContainer>
              </ChartCard>
            </div>
          </section>

          <section id="products">
            <SectionTitle number="02" title="Category & Product Performance" subtitle="Identify high-performing categories and products" />
            <div className="chart-grid two-columns">
              <ChartCard title="Category-wise Profit" subtitle="Profit generated by each category">
                <ResponsiveContainer width="100%" height={350}>
                  <BarChart data={categoryData} layout="vertical" margin={{ left: 25 }}>
                    <CartesianGrid strokeDasharray="3 3" horizontal={false} />
                    <XAxis type="number" tickFormatter={(v) => `₹${(v / 100000).toFixed(0)}L`} />
                    <YAxis type="category" dataKey="category" width={145} tick={{ fontSize: 11 }} />
                    <Tooltip formatter={(v) => money(v)} />
                    <Bar dataKey="profit" name="Profit" fill="#52799d" radius={[0, 4, 4, 0]} />
                  </BarChart>
                </ResponsiveContainer>
              </ChartCard>
              <ChartCard title="Top 10 Products by Sales" subtitle="Products ranked by total sales">
                <ResponsiveContainer width="100%" height={300}>
                  <BarChart data={topProducts} layout="vertical" margin={{ left: 15 }}>
                    <CartesianGrid strokeDasharray="3 3" horizontal={false} />
                    <XAxis type="number" tickFormatter={(v) => `₹${(v / 100000).toFixed(0)}L`} />
                    <YAxis type="category" dataKey="product" width={145} tick={{ fontSize: 10 }} />
                    <Tooltip formatter={(v) => money(v)} />
                    <Bar dataKey="sales" name="Sales" fill="#315b85" radius={[0, 4, 4, 0]} />
                  </BarChart>
                </ResponsiveContainer>
              </ChartCard>
            </div>
            <div className="table-card">
              <div className="card-heading"><div><h3>Category Performance Summary</h3><p>Sales, profit and units sold</p></div></div>
              <div className="table-wrap">
                <table>
                  <thead><tr><th>Category</th><th>Sales</th><th>Profit</th><th>Units Sold</th></tr></thead>
                  <tbody>{categoryData.map((c) => (
                    <tr key={c.category}><td>{c.category}</td><td>{money(c.sales)}</td><td>{money(c.profit)}</td><td>{number(c.units)}</td></tr>
                  ))}</tbody>
                </table>
              </div>
            </div>
          </section>

          <section id="orders">
            <SectionTitle number="03" title="Order Status & Revenue Loss" subtitle="Monitor fulfilment outcomes, returns and cancellations" />
            <div className="chart-grid two-columns">
              <ChartCard title="Order Status Distribution" subtitle="Number of orders by status">
                <ResponsiveContainer width="100%" height={290}>
                  <BarChart data={statusData}>
                    <CartesianGrid strokeDasharray="3 3" vertical={false} />
                    <XAxis dataKey="status" />
                    <YAxis />
                    <Tooltip />
                    <Bar dataKey="orders" name="Orders" fill="#52799d" radius={[4, 4, 0, 0]} />
                  </BarChart>
                </ResponsiveContainer>
              </ChartCard>
              <div className="metric-panel">
                <h3>Order Health Indicators</h3>
                <p>Share of orders by outcome</p>
                {statusData.map((s) => (
                  <div className="status-row" key={s.status}>
                    <div><span>{s.status}</span><strong>{number(s.orders)}</strong></div>
                    <div className="progress-track"><div style={{ width: `${filtered.length ? (s.orders / filtered.length) * 100 : 0}%` }} /></div>
                    <small>{filtered.length ? ((s.orders / filtered.length) * 100).toFixed(1) : "0.0"}% of orders</small>
                  </div>
                ))}
                <div className="loss-summary"><AlertCircle size={17} /><span>Returned and cancelled orders have zero recorded profit in this dataset.</span></div>
              </div>
            </div>

  <div className="chart-grid">
    <ChartCard
      title="Category-wise Returns & Cancellations"
      subtitle="Returned and cancelled orders across product categories"
    >
      <ResponsiveContainer width="100%" height={300}>
        <BarChart data={categoryStatusData} layout="vertical" margin={{ left: 20 }}>
          <CartesianGrid strokeDasharray="3 3" horizontal={false} />
          <XAxis type="number" />
          <YAxis
            type="category"
            dataKey="category"
            width={150}
            tick={{ fontSize: 10 }}
          />
          <Tooltip />
          <Legend />
          <Bar
            dataKey="returned"
            name="Returned Orders"
            fill="#6689ad"
            radius={[0, 4, 4, 0]}
          />
          <Bar
            dataKey="cancelled"
            name="Cancelled Orders"
            fill="#b5c5d3"
            radius={[0, 4, 4, 0]}
          />
        </BarChart>
      </ResponsiveContainer>
    </ChartCard>
  </div>

          </section>

          <section id="operations">
            <SectionTitle number="04" title="Payment, Fulfilment & Geographic Performance" subtitle="Understand operational and regional performance" />
            <div className="chart-grid two-columns">
              
<ChartCard title="Sales & Profit by Payment Method" subtitle="Compare revenue and profit across payment channels">
  <ResponsiveContainer width="100%" height={290}>
    <BarChart data={paymentData} layout="vertical" margin={{ left: 20 }}>
      <CartesianGrid strokeDasharray="3 3" horizontal={false} />
      <XAxis type="number" tickFormatter={(v) => `₹${(v / 100000).toFixed(0)}L`} />
      <YAxis type="category" dataKey="method" width={145} tick={{ fontSize: 10 }} />
      <Tooltip formatter={(v) => money(v)} />
      <Legend />
      <Bar dataKey="sales" name="Sales" fill="#52799d" radius={[0, 4, 4, 0]} />
      <Bar dataKey="profit" name="Profit" fill="#b5c5d3" radius={[0, 4, 4, 0]} />
    </BarChart>
  </ResponsiveContainer>
</ChartCard>

              <ChartCard title="Sales by Fulfilment Method" subtitle="Revenue by fulfilment channel">
                <ResponsiveContainer width="100%" height={290}>
                  <BarChart data={fulfilmentData}>
                    <CartesianGrid strokeDasharray="3 3" vertical={false} />
                    <XAxis dataKey="method" tick={{ fontSize: 10 }} />
                    <YAxis tickFormatter={(v) => `₹${(v / 100000).toFixed(0)}L`} />
                    <Tooltip formatter={(v) => money(v)} />
                    <Bar dataKey="sales" name="Sales" fill="#6689ad" radius={[4, 4, 0, 0]} />
                    <Bar dataKey="profit" name="Profit" fill="#b5c5d3" radius={[4, 4, 0, 0]} />
                    <Legend />
                  </BarChart>
                </ResponsiveContainer>
              </ChartCard>
            </div>
            <div className="table-card">
              <div className="card-heading"><div><h3>Geographic Performance by State</h3><p>Regional sales, profit and order volume</p></div><MapPin size={19} /></div>
              <div className="table-wrap">
                <table>
                  <thead><tr><th>State</th><th>Sales</th><th>Profit</th><th>Orders</th></tr></thead>
                  <tbody>{stateData.map((s) => (
                    <tr key={s.state}><td>{s.state}</td><td>{money(s.sales)}</td><td>{money(s.profit)}</td><td>{number(s.orders)}</td></tr>
                  ))}</tbody>
                </table>
              </div>
            </div>
          </section>

          <footer className="footer">
            <span>Amazon India Business Intelligence Dashboard</span>
            <span>Source: Amazon Sales Data India · {number(orders.length)} records</span>
          </footer>
        </div>
      </main>
    </div>
  );
}

function KPI({ icon, label, value, note }) {
  return (
    <div className="kpi-card">
      <div className="kpi-top"><span>{label}</span><div className="kpi-icon">{icon}</div></div>
      <strong>{value}</strong>
      <small>{note}</small>
    </div>
  );
}

function SectionTitle({ number: sectionNumber, title, subtitle }) {
  return (
    <div className="section-title">
      <span>{sectionNumber}</span>
      <div><h2>{title}</h2><p>{subtitle}</p></div>
    </div>
  );
}

function ChartCard({ title, subtitle, children }) {
  return (
    <div className="chart-card">
      <div className="card-heading"><div><h3>{title}</h3><p>{subtitle}</p></div></div>
      {children}
    </div>
  );
}

export default App;
