import { useState, useCallback, useRef, useEffect } from "react";
import * as XLSX from "xlsx";

// ── Client data from "Client Details.xlsx" ──
const CLIENTS = [
  { name: "Claesolutions", location: "US", homeUrl: "https://goclae.com/", jobUrl: "https://www.clae-goldmanteam.com/energy-consultantforestpark", clientType: "Direct Employer - Door to door salesman", campaignType: "Drive applications" },
  { name: "Little Wheel", location: "US", homeUrl: "https://littlewheel.com/", jobUrl: "https://app.littlewheel.com/apply", clientType: "Online Casino Game Testers", campaignType: "Drive applications" },
  { name: "Toolbelt", location: "US", homeUrl: "https://www.toolbelt.work/", jobUrl: null, clientType: "On demand contractors and tradespeople (electrician, roofer, bolter)", campaignType: "Drive signups" },
  { name: "Threehyphens", location: "US", homeUrl: "https://www.threehyphens.com/", jobUrl: "https://earnhaus.com/landing3", clientType: "Survey Board", campaignType: "Drive signups" },
  { name: "arroyomedia", location: "US, CA, UK, AUS", homeUrl: "https://arroyomedia.com/", jobUrl: "https://lfyi.boldlineoffers.com/", clientType: "Product Review Board", campaignType: "Drive signups" },
  { name: "Reeledge", location: "US", homeUrl: null, jobUrl: "https://re-apply-2.netlify.app/A7724/", clientType: "Online Casino Game Testers", campaignType: "Drive applications" },
  { name: "RLDG", location: "US", homeUrl: null, jobUrl: "https://re-apply-2.netlify.app/apply/contact", clientType: "Online Casino Game Testers", campaignType: "Drive applications" },
  { name: "Apex", location: "US", homeUrl: "https://apexfocusgroup.com/", jobUrl: "https://apexfocusgroup.com/register1a_misc.php", clientType: "Survey Board", campaignType: "Drive signups" },
  { name: "USE", location: "US", homeUrl: "https://www.unionstreetenterprises.com/", jobUrl: "https://www.levelsurveys.com/", clientType: "Market Research", campaignType: "Drive signups" },
  { name: "The House of Jobs", location: "Germany", homeUrl: null, jobUrl: "https://nederlandvacature.nl/", clientType: "Job Board", campaignType: "Drive Clicks" },
  { name: "Joof", location: "Germany", homeUrl: null, jobUrl: "https://joof.nl/", clientType: "Job Board", campaignType: "Drive Clicks" },
  { name: "Whatif Media", location: "US", homeUrl: "https://whatifmediagroup.com/", jobUrl: "https://go.wiadn.com/", clientType: "Job Board", campaignType: "Drive Signups" },
  { name: "Joblift", location: "Germany", homeUrl: "https://joblift.com/", jobUrl: "https://nordsee.klaaryo.com/career/", clientType: "Job Board", campaignType: "Drive Clicks" },
  { name: "TowardJobs", location: "US", homeUrl: null, jobUrl: "https://surveys.gobranded.com/", clientType: "Survey Board", campaignType: "Drive signups" },
  { name: "Poplin", location: "US", homeUrl: null, jobUrl: "https://poplin.co/work-from-home", clientType: "On-demand laundry people", campaignType: "Drive Signups" },
  { name: "LeisureJobs", location: "UK", homeUrl: null, jobUrl: "https://www.leisurejobs.com/", clientType: "Job Board", campaignType: "Drive Clicks" },
];

// ── Utility: parse CSV text ──
function parseCsv(text) {
  const lines = text.trim().split("\n");
  if (lines.length < 2) return { headers: [], rows: [] };
  const parseRow = (line) => {
    const result = [];
    let current = "";
    let inQuotes = false;
    for (let i = 0; i < line.length; i++) {
      const ch = line[i];
      if (ch === '"') { inQuotes = !inQuotes; }
      else if (ch === "," && !inQuotes) { result.push(current.trim()); current = ""; }
      else { current += ch; }
    }
    result.push(current.trim());
    return result;
  };
  const headers = parseRow(lines[0]);
  const rows = lines.slice(1).filter(l => l.trim()).map(parseRow);
  return { headers, rows };
}

// ── Utility: parse XLSX via SheetJS (npm import) ──
function parseXlsx(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const wb = XLSX.read(data, { type: "array" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const json = XLSX.utils.sheet_to_json(ws, { defval: "" });
        resolve(json);
      } catch (err) { reject(err); }
    };
    reader.onerror = reject;
    reader.readAsArrayBuffer(file);
  });
}

// ── Generate AI-style Client Summary ──
function generateClientSummary(client) {
  const typeDescriptions = {
    "Direct Employer - Door to door salesman": `${client.name} is a direct employer specializing in door-to-door sales operations. They recruit field sales representatives who engage directly with potential customers at their homes or businesses. This is a high-turnover industry where the speed and volume of qualified applicants directly impacts revenue.`,
    "Online Casino Game Testers": `${client.name} operates in the online gaming and casino testing space. They recruit testers to evaluate casino games for quality, user experience, and compliance. This niche requires a steady pipeline of candidates comfortable with remote work and digital platforms.`,
    "On demand contractors and tradespeople (electrician, roofer, bolter)": `${client.name} is a platform connecting on-demand contractors and skilled tradespeople (electricians, roofers, bolters, etc.) with customers. They operate a gig-economy model for the trades industry, requiring a constant flow of qualified, licensed professionals.`,
    "Survey Board": `${client.name} operates as a survey/focus group panel platform. They recruit panelists to participate in paid market research studies, surveys, and focus groups. Their business model depends on maintaining a large, diverse pool of active panelists to fulfill research demand.`,
    "Product Review Board": `${client.name} runs a product review board where users sign up to test and review products. They need a broad demographic of reviewers to provide authentic feedback across various product categories, making diverse candidate sourcing critical.`,
    "Market Research": `${client.name} is in the market research industry, recruiting participants for surveys and research panels. They need high-quality signups from diverse demographics to maintain the integrity and value of their research data.`,
    "Job Board": `${client.name} operates as a job board connecting employers with candidates. Their revenue model depends on driving quality traffic to job listings—measured by clicks, applications, and ultimately successful hires.`,
    "On-demand laundry people": `${client.name} is an on-demand laundry service platform that connects customers with laundry professionals who work from home. They need to continuously recruit reliable individuals to maintain service coverage across their operating areas.`,
  };

  const joveoValue = {
    "Drive applications": `**How Joveo Adds Value:** Joveo's programmatic recruitment advertising platform can optimize ${client.name}'s candidate pipeline by:\n• Targeting high-intent job seekers across 100+ publisher channels to maximize qualified applications\n• Using ML-driven bid optimization to reduce CPA while maintaining application volume\n• Providing real-time attribution and analytics to identify which sources deliver the best applicant-to-hire conversion rates\n• Dynamically reallocating budget toward top-performing channels to improve ROI`,
    "Drive signups": `**How Joveo Adds Value:** Joveo can accelerate ${client.name}'s user acquisition by:\n• Distributing signup opportunities across a diverse programmatic publisher network to reach untapped audiences\n• Optimizing cost-per-signup through intelligent bidding algorithms that learn which audiences convert best\n• Providing granular analytics on signup quality and downstream engagement to refine targeting\n• Scaling campaigns up or down dynamically based on signup targets and budget constraints`,
    "Drive Signups": `**How Joveo Adds Value:** Joveo can accelerate ${client.name}'s user acquisition by:\n• Distributing signup opportunities across a diverse programmatic publisher network to reach untapped audiences\n• Optimizing cost-per-signup through intelligent bidding algorithms that learn which audiences convert best\n• Providing granular analytics on signup quality and downstream engagement to refine targeting\n• Scaling campaigns up or down dynamically based on signup targets and budget constraints`,
    "Drive Clicks": `**How Joveo Adds Value:** Joveo drives high-quality traffic to ${client.name}'s job listings by:\n• Programmatically distributing listings across premium publisher channels to maximize relevant clicks\n• Using CPC optimization to ensure every click delivers maximum value within budget\n• Providing click-quality analytics to filter out bot traffic and ensure genuine candidate engagement\n• Enabling geographic and demographic targeting to match the right candidates with the right listings`,
  };

  const desc = typeDescriptions[client.clientType] || `${client.name} is a ${client.clientType} operating in ${client.location}. They use Joveo to drive quality traffic and ${client.campaignType.toLowerCase()}.`;
  const value = joveoValue[client.campaignType] || `Joveo helps ${client.name} by programmatically optimizing their recruitment advertising to ${client.campaignType.toLowerCase()} more efficiently.`;

  return { description: desc, joveoValue: value };
}

// ── Analyze Apex CSV data ──
function analyzeApexData(headers, rows) {
  const nameIdx = headers.indexOf("Name");
  const spendIdx = headers.indexOf("Spend");
  const netSpendIdx = headers.indexOf("Net Spend");
  const profitIdx = headers.indexOf("Profit");
  const clicksIdx = headers.indexOf("Sponsored Clicks");
  const appliesIdx = headers.indexOf("Sponsored Applies");
  const cpaIdx = headers.indexOf("CPA");
  const cpcIdx = headers.indexOf("CPC");
  const ctaIdx = headers.indexOf("Sponsored CTA%");
  const statusIdx = headers.indexOf("Status");
  const liveIdx = headers.indexOf("Live");
  const budgetIdx = headers.indexOf("Net Budget Value");
  const markupIdx = headers.indexOf("Mark Up %");

  const parseMoney = (v) => parseFloat((v || "0").replace(/[$,\s]/g, "")) || 0;
  const parseNum = (v) => parseFloat((v || "0").replace(/[,$\s]/g, "")) || 0;

  const publishers = rows.filter(r => r.length > 1 && r[nameIdx]).map(r => ({
    name: r[nameIdx] || "",
    status: r[statusIdx] || "",
    live: r[liveIdx] === "true",
    spend: parseMoney(r[spendIdx]),
    netSpend: parseMoney(r[netSpendIdx]),
    profit: parseMoney(r[profitIdx]),
    clicks: parseNum(r[clicksIdx]),
    applies: parseNum(r[appliesIdx]),
    cpa: parseMoney(r[cpaIdx]),
    cpc: parseMoney(r[cpcIdx]),
    cta: parseNum(r[ctaIdx]),
    budget: parseMoney(r[budgetIdx]),
    markup: parseNum(r[markupIdx]),
  }));

  const active = publishers.filter(p => p.live);
  const withSpend = active.filter(p => p.spend > 0);
  const totalSpend = withSpend.reduce((s, p) => s + p.spend, 0);
  const totalProfit = withSpend.reduce((s, p) => s + p.profit, 0);
  const totalClicks = withSpend.reduce((s, p) => s + p.clicks, 0);
  const totalApplies = withSpend.reduce((s, p) => s + p.applies, 0);

  const topByProfit = [...withSpend].sort((a, b) => b.profit - a.profit);
  const topByApplies = [...withSpend].sort((a, b) => b.applies - a.applies);
  const topByClicks = [...withSpend].sort((a, b) => b.clicks - a.clicks);

  return {
    publishers, active, withSpend, totalSpend, totalProfit, totalClicks, totalApplies,
    topByProfit, topByApplies, topByClicks,
    avgCpa: totalApplies > 0 ? totalSpend / totalApplies : 0,
    avgCpc: totalClicks > 0 ? totalSpend / totalClicks : 0,
    overallCta: totalClicks > 0 ? (totalApplies / totalClicks) * 100 : 0,
  };
}

// ── Analyze Campaign Performance XLSX ──
function analyzeCampaignData(rows) {
  const groups = {};
  const dailyData = {};

  rows.forEach(r => {
    const group = r["Job group name"] || r["Campaign name"] || "Unknown";
    const day = r["Day wise"] || "";
    const clicks = Number(r["Clicks"]) || 0;
    const spend = Number(r["Spend"]) || 0;
    const applies = Number(r["Applies"]) || 0;
    const cpc = Number(r["CPC"]) || 0;
    const cpa = Number(r["CPA"]) || 0;
    const applyStarts = Number(r["Apply starts"]) || 0;

    if (!groups[group]) groups[group] = { clicks: 0, spend: 0, applies: 0, applyStarts: 0, days: 0, cpcs: [], cpas: [], dailySpend: [] };
    groups[group].clicks += clicks;
    groups[group].spend += spend;
    groups[group].applies += applies;
    groups[group].applyStarts += applyStarts;
    groups[group].days += 1;
    groups[group].cpcs.push(cpc);
    groups[group].cpas.push(cpa);
    groups[group].dailySpend.push({ day, spend, clicks, applies });

    if (!dailyData[day]) dailyData[day] = { clicks: 0, spend: 0, applies: 0 };
    dailyData[day].clicks += clicks;
    dailyData[day].spend += spend;
    dailyData[day].applies += applies;
  });

  const sortedDays = Object.keys(dailyData).sort();
  const totalSpend = rows.reduce((s, r) => s + (Number(r["Spend"]) || 0), 0);
  const totalClicks = rows.reduce((s, r) => s + (Number(r["Clicks"]) || 0), 0);
  const totalApplies = rows.reduce((s, r) => s + (Number(r["Applies"]) || 0), 0);
  const totalApplyStarts = rows.reduce((s, r) => s + (Number(r["Apply starts"]) || 0), 0);

  // Week-over-week: split days into two halves
  const midpoint = Math.floor(sortedDays.length / 2);
  const week1Days = sortedDays.slice(0, midpoint);
  const week2Days = sortedDays.slice(midpoint);

  const weekAgg = (days) => {
    let s = 0, c = 0, a = 0;
    days.forEach(d => { s += dailyData[d].spend; c += dailyData[d].clicks; a += dailyData[d].applies; });
    return { spend: s, clicks: c, applies: a, avgCpc: c > 0 ? s / c : 0, avgCpa: a > 0 ? s / a : 0 };
  };

  return {
    groups, dailyData, sortedDays, totalSpend, totalClicks, totalApplies, totalApplyStarts,
    week1: weekAgg(week1Days), week2: weekAgg(week2Days), week1Days, week2Days,
  };
}

// ── Analyze Job Performance XLSX ──
function analyzeJobData(rows) {
  const byTitle = {};
  const byPublisher = {};
  const byCity = {};
  const byGroup = {};

  rows.forEach(r => {
    const title = r["Job title"] || "Unknown";
    const pub = r["Publisher name"] || "Unknown";
    const city = r["Job city"] || "Unknown";
    const group = r["Job group name"] || "Unknown";
    const clicks = Number(r["Clicks"]) || 0;
    const spend = Number(r["Spend"]) || 0;
    const applies = Number(r["Applies"]) || 0;

    [
      [byTitle, title], [byPublisher, pub], [byCity, city], [byGroup, group]
    ].forEach(([obj, key]) => {
      if (!obj[key]) obj[key] = { clicks: 0, spend: 0, applies: 0 };
      obj[key].clicks += clicks;
      obj[key].spend += spend;
      obj[key].applies += applies;
    });
  });

  return { byTitle, byPublisher, byCity, byGroup };
}

// ── Card / Panel components ──
const Card = ({ title, children, className = "" }) => (
  <div className={`bg-white rounded-2xl border border-gray-100 overflow-hidden shadow-sm ${className}`}>
    {title && <div className="px-6 py-4 border-b border-gray-100"><h3 className="text-sm font-semibold text-gray-900 uppercase tracking-wide">{title}</h3></div>}
    <div className="p-6">{children}</div>
  </div>
);

const Stat = ({ label, value, sub, color = "text-gray-900" }) => (
  <div className="text-center">
    <div className={`text-3xl font-bold ${color}`}>{value}</div>
    <div className="text-xs text-gray-600 mt-2 font-medium">{label}</div>
    {sub && <div className="text-xs text-gray-400 mt-1">{sub}</div>}
  </div>
);

const Badge = ({ children, color = "blue" }) => {
  const colors = {
    blue: "bg-blue-100 text-blue-700",
    green: "bg-emerald-100 text-emerald-700",
    red: "bg-red-100 text-red-700",
    yellow: "bg-amber-100 text-amber-700",
    gray: "bg-gray-100 text-gray-600",
    purple: "bg-purple-100 text-purple-700",
  };
  return <span className={`inline-block px-3 py-1 rounded-full text-xs font-medium ${colors[color]}`}>{children}</span>;
};

// ── Tab component (pill-style) ──
const Tabs = ({ tabs, active, onChange }) => (
  <div className="flex gap-2">
    {tabs.map(t => (
      <button key={t.id} onClick={() => onChange(t.id)}
        className={`px-5 py-2.5 rounded-full text-sm font-medium transition-all ${active === t.id
          ? "bg-purple-600 text-white shadow-lg"
          : "bg-gray-100 text-gray-700 hover:bg-gray-200"}`}>
        {t.label}
      </button>
    ))}
  </div>
);

// ══════════════════════════════════════════════════
//  WORKFLOW 1: Client Overview
// ══════════════════════════════════════════════════
const ClientOverview = () => {
  const [selected, setSelected] = useState("");
  const client = CLIENTS.find(c => c.name === selected);
  const summary = client ? generateClientSummary(client) : null;

  return (
    <div className="space-y-6">
      <Card title="Select Client">
        <select value={selected} onChange={e => setSelected(e.target.value)}
          className="w-full p-3 border border-gray-200 rounded-xl bg-white text-gray-800 focus:ring-2 focus:ring-purple-500 focus:border-purple-500 transition font-medium">
          <option value="">-- Choose a client --</option>
          {CLIENTS.map(c => <option key={c.name} value={c.name}>{c.name} ({c.location})</option>)}
        </select>
      </Card>

      {client && (
        <>
          <Card title="Client Profile">
            <div className="grid grid-cols-2 gap-6 mb-6">
              <div><span className="text-xs text-gray-600 block font-medium mb-2">Location</span><span className="font-semibold text-gray-900">{client.location}</span></div>
              <div><span className="text-xs text-gray-600 block font-medium mb-2">Client Type</span><Badge color="purple">{client.clientType}</Badge></div>
              <div><span className="text-xs text-gray-600 block font-medium mb-2">Campaign Goal</span><Badge color="blue">{client.campaignType}</Badge></div>
              <div>
                <span className="text-xs text-gray-600 block font-medium mb-2">Website</span>
                {client.homeUrl ? <a href={client.homeUrl} target="_blank" rel="noopener" className="text-purple-600 hover:text-purple-700 font-medium text-sm">{client.homeUrl}</a> : <span className="text-gray-400 text-sm">N/A</span>}
              </div>
            </div>
            {client.jobUrl && (
              <div className="mt-6 pt-6 border-t border-gray-100">
                <span className="text-xs text-gray-600 block font-medium mb-2">Job / Landing Page URL</span>
                <a href={client.jobUrl} target="_blank" rel="noopener" className="text-purple-600 hover:text-purple-700 text-sm break-all font-medium">{client.jobUrl.length > 80 ? client.jobUrl.slice(0, 80) + "..." : client.jobUrl}</a>
              </div>
            )}
          </Card>

          <Card title="Business Summary">
            <p className="text-gray-700 leading-relaxed whitespace-pre-line">{summary.description}</p>
          </Card>

          <Card title="Joveo Value Proposition">
            <div className="text-gray-700 leading-relaxed whitespace-pre-line">{summary.joveoValue}</div>
          </Card>

          <Card title="Suggested Talking Points for Call">
            <ul className="space-y-3 text-sm text-gray-700">
              <li className="flex gap-3"><span className="text-purple-600 font-bold flex-shrink-0 pt-0.5">1.</span><span>Review current campaign performance metrics and spend efficiency</span></li>
              <li className="flex gap-3"><span className="text-purple-600 font-bold flex-shrink-0 pt-0.5">2.</span><span>Discuss top-performing publisher channels and potential to scale</span></li>
              <li className="flex gap-3"><span className="text-purple-600 font-bold flex-shrink-0 pt-0.5">3.</span><span>Identify any quality concerns with traffic or signups/applications</span></li>
              <li className="flex gap-3"><span className="text-purple-600 font-bold flex-shrink-0 pt-0.5">4.</span><span>Align on next month's budget allocation and {client.campaignType.toLowerCase()} targets</span></li>
              <li className="flex gap-3"><span className="text-purple-600 font-bold flex-shrink-0 pt-0.5">5.</span><span>Explore opportunities to expand into new geographies or channels</span></li>
            </ul>
          </Card>
        </>
      )}
    </div>
  );
};

// ══════════════════════════════════════════════════
//  WORKFLOW 2: Monthly Publisher Performance (CSV)
// ══════════════════════════════════════════════════
const MonthlyPerformance = () => {
  const [data, setData] = useState(null);
  const [fileName, setFileName] = useState(null);
  const [analysis, setAnalysis] = useState(null);
  const [tab, setTab] = useState("client");
  const [loading, setLoading] = useState(false);
  const fileRef = useRef();

  const handleFile = async (file) => {
    setFileName(file.name);
    setAnalysis(null);
    const text = await file.text();
    const parsed = parseCsv(text);
    setData(parsed);
  };

  const generateReport = () => {
    if (!data || data.rows.length === 0) return;
    setLoading(true);
    setTimeout(() => {
      setAnalysis(analyzeApexData(data.headers, data.rows));
      setLoading(false);
    }, 400);
  };

  const fmt = (n, d = 2) => typeof n === "number" ? n.toLocaleString(undefined, { minimumFractionDigits: d, maximumFractionDigits: d }) : n;
  const fmtM = (n) => "$" + fmt(n);

  return (
    <div className="space-y-6">
      <Card title="Upload Monthly Performance CSV">
        <div className="border-2 border-dashed border-gray-300 rounded-xl p-8 text-center hover:border-purple-400 transition cursor-pointer"
          onClick={() => fileRef.current?.click()}
          onDragOver={e => { e.preventDefault(); e.currentTarget.classList.add("border-purple-400", "bg-purple-50"); }}
          onDragLeave={e => { e.currentTarget.classList.remove("border-purple-400", "bg-purple-50"); }}
          onDrop={e => { e.preventDefault(); e.currentTarget.classList.remove("border-purple-400", "bg-purple-50"); if (e.dataTransfer.files[0]) handleFile(e.dataTransfer.files[0]); }}>
          {fileName ? (
            <>
              <div className="text-4xl mb-3">✅</div>
              <p className="text-emerald-700 font-semibold">{fileName}</p>
              <p className="text-gray-500 text-sm mt-2">{data ? `${data.rows.length} data rows loaded` : "Parsing..."} — click to replace</p>
            </>
          ) : (
            <>
              <div className="text-4xl mb-3">📄</div>
              <p className="text-gray-800 font-semibold">Drop your CSV file here or click to browse</p>
              <p className="text-gray-500 text-sm mt-2">e.g., Apex Focus Group_April 8th.csv</p>
            </>
          )}
          <input ref={fileRef} type="file" accept=".csv" className="hidden" onChange={e => { if (e.target.files[0]) handleFile(e.target.files[0]); }} />
        </div>
        {data && !analysis && (
          <button onClick={generateReport} disabled={loading}
            className="mt-6 w-full py-3 px-6 bg-purple-600 text-white font-semibold rounded-xl shadow-lg hover:bg-purple-700 transition-all disabled:opacity-50 disabled:cursor-not-allowed">
            {loading ? (
              <span className="flex items-center justify-center gap-2">
                <svg className="animate-spin h-5 w-5 text-white" viewBox="0 0 24 24"><circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4" fill="none" /><path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4z" /></svg>
                Generating Report...
              </span>
            ) : "Generate Report"}
          </button>
        )}
        {analysis && (
          <button onClick={() => { setAnalysis(null); setData(null); setFileName(null); }}
            className="mt-4 w-full py-2 px-4 border border-gray-300 text-gray-600 font-medium rounded-xl hover:bg-gray-50 transition">
            Clear & Upload New File
          </button>
        )}
      </Card>

      {analysis && (
        <>
          <div className="flex gap-3">
            <Tabs tabs={[{ id: "client", label: "Client-Facing Report" }, { id: "internal", label: "Internal Analysis" }]} active={tab} onChange={setTab} />
          </div>

          {tab === "client" && (
            <>
              <Card title="Monthly Performance Overview">
                <div className="grid grid-cols-4 gap-6">
                  <Stat label="Total Spend" value={fmtM(analysis.totalSpend)} color="text-purple-700" />
                  <Stat label="Total Clicks" value={analysis.totalClicks.toLocaleString()} />
                  <Stat label="Total Applies" value={analysis.totalApplies.toLocaleString()} />
                  <Stat label="Overall CTA%" value={fmt(analysis.overallCta) + "%"} color="text-emerald-700" />
                </div>
              </Card>

              <Card title="Performance by Publisher">
                <div className="overflow-x-auto">
                  <table className="w-full text-sm">
                    <thead><tr className="border-b border-gray-200 text-left">
                      <th className="py-3 px-4 text-gray-600 font-semibold">Publisher</th>
                      <th className="py-3 px-4 text-gray-600 font-semibold text-right">Spend</th>
                      <th className="py-3 px-4 text-gray-600 font-semibold text-right">Clicks</th>
                      <th className="py-3 px-4 text-gray-600 font-semibold text-right">Applies</th>
                      <th className="py-3 px-4 text-gray-600 font-semibold text-right">CPA</th>
                      <th className="py-3 px-4 text-gray-600 font-semibold text-right">CTA%</th>
                      <th className="py-3 px-4 text-gray-600 font-semibold">Status</th>
                    </tr></thead>
                    <tbody>
                      {analysis.active.filter(p => p.spend > 0).sort((a, b) => b.spend - a.spend).map((p, idx) => (
                        <tr key={p.name} className={`border-b border-gray-100 ${idx % 2 === 0 ? 'bg-white' : 'bg-gray-50'} hover:bg-purple-50 transition`}>
                          <td className="py-3 px-4 font-semibold text-gray-900">{p.name}</td>
                          <td className="py-3 px-4 text-right text-gray-700">{fmtM(p.spend)}</td>
                          <td className="py-3 px-4 text-right text-gray-700">{p.clicks.toLocaleString()}</td>
                          <td className="py-3 px-4 text-right text-gray-700">{p.applies.toLocaleString()}</td>
                          <td className="py-3 px-4 text-right text-gray-700">{fmtM(p.cpa)}</td>
                          <td className="py-3 px-4 text-right text-gray-700">{fmt(p.cta)}%</td>
                          <td className="py-3 px-4"><Badge color="green">Active</Badge></td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </Card>

              <Card title="Key Highlights">
                <div className="space-y-3 text-sm text-gray-700">
                  {analysis.topByApplies[0] && (
                    <div className="flex items-start gap-3"><span className="text-emerald-500 text-xl flex-shrink-0">✓</span>
                      <span><strong>{analysis.topByApplies[0].name}</strong> leads in apply volume with {analysis.topByApplies[0].applies.toLocaleString()} applies at a CPA of {fmtM(analysis.topByApplies[0].cpa)}</span>
                    </div>
                  )}
                  <div className="flex items-start gap-3"><span className="text-emerald-500 text-xl flex-shrink-0">✓</span>
                    <span>Overall click-to-apply rate is <strong>{fmt(analysis.overallCta)}%</strong>, indicating strong traffic quality from active publishers</span>
                  </div>
                  <div className="flex items-start gap-3"><span className="text-emerald-500 text-xl flex-shrink-0">✓</span>
                    <span><strong>{analysis.active.length}</strong> publishers active, <strong>{analysis.withSpend.length}</strong> with active spend this month</span>
                  </div>
                </div>
              </Card>
            </>
          )}

          {tab === "internal" && (
            <>
              <Card title="Profitability Analysis">
                <div className="grid grid-cols-3 gap-6 mb-6">
                  <Stat label="Total Gross Spend" value={fmtM(analysis.totalSpend)} />
                  <Stat label="Total Profit" value={fmtM(analysis.totalProfit)} color="text-emerald-700" />
                  <Stat label="Profit Margin" value={fmt(analysis.totalSpend > 0 ? (analysis.totalProfit / analysis.totalSpend) * 100 : 0) + "%"} />
                </div>
                <h4 className="font-semibold text-gray-900 text-sm mb-4">Top Publishers by Profit</h4>
                <div className="overflow-x-auto">
                  <table className="w-full text-sm">
                    <thead><tr className="border-b border-gray-200 text-left">
                      <th className="py-3 px-4 text-gray-600 font-semibold">Publisher</th>
                      <th className="py-3 px-4 text-gray-600 font-semibold text-right">Spend</th>
                      <th className="py-3 px-4 text-gray-600 font-semibold text-right">Net Spend</th>
                      <th className="py-3 px-4 text-gray-600 font-semibold text-right">Profit</th>
                      <th className="py-3 px-4 text-gray-600 font-semibold text-right">Markup %</th>
                      <th className="py-3 px-4 text-gray-600 font-semibold text-right">Budget</th>
                    </tr></thead>
                    <tbody>
                      {analysis.topByProfit.map((p, idx) => (
                        <tr key={p.name} className={`border-b border-gray-100 ${idx % 2 === 0 ? 'bg-white' : 'bg-gray-50'} hover:bg-purple-50 transition`}>
                          <td className="py-3 px-4 font-semibold text-gray-900">{p.name}</td>
                          <td className="py-3 px-4 text-right text-gray-700">{fmtM(p.spend)}</td>
                          <td className="py-3 px-4 text-right text-gray-700">{fmtM(p.netSpend)}</td>
                          <td className="py-3 px-4 text-right font-semibold text-emerald-700">{fmtM(p.profit)}</td>
                          <td className="py-3 px-4 text-right text-gray-700">{p.markup > 100 ? fmt(p.markup, 0) + "%" : fmt(p.markup) + "%"}</td>
                          <td className="py-3 px-4 text-right text-gray-700">{p.budget > 0 ? fmtM(p.budget) : "—"}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </Card>

              <Card title="Internal Recommendations">
                <div className="space-y-4 text-sm text-gray-700">
                  {analysis.topByProfit[0] && (
                    <div className="p-4 bg-emerald-50 rounded-xl border border-emerald-200">
                      <strong className="text-emerald-900">Scale Up:</strong> {analysis.topByProfit[0].name} is the most profitable publisher (${fmt(analysis.topByProfit[0].profit)} profit). Explore increasing budget allocation and bid amounts to capture more volume.
                    </div>
                  )}
                  {analysis.active.filter(p => p.spend === 0).length > 0 && (
                    <div className="p-4 bg-amber-50 rounded-xl border border-amber-200">
                      <strong className="text-amber-900">Evaluate Inactive Publishers:</strong> {analysis.active.filter(p => p.spend === 0).length} active publishers have zero spend. Review whether these need bid adjustments, feed updates, or should be paused.
                    </div>
                  )}
                  <div className="p-4 bg-blue-50 rounded-xl border border-blue-200">
                    <strong className="text-blue-900">Budget Utilization:</strong> Compare net budget allocations vs actual spend across publishers. Several publishers have budget headroom that could be reallocated to higher-performing channels.
                  </div>
                </div>
              </Card>
            </>
          )}
        </>
      )}
    </div>
  );
};

// ══════════════════════════════════════════════════
//  WORKFLOW 3: Campaign & Job Performance (XLSX)
// ══════════════════════════════════════════════════
const CampaignJobAnalysis = () => {
  const [campaignData, setCampaignData] = useState(null);
  const [campaignFileName, setCampaignFileName] = useState(null);
  const [jobData, setJobData] = useState(null);
  const [jobFileName, setJobFileName] = useState(null);
  const [campAnalysis, setCampAnalysis] = useState(null);
  const [jobAnalysis, setJobAnalysis] = useState(null);
  const [activeSection, setActiveSection] = useState("summary");
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState(null);
  const campRef = useRef();
  const jobRef = useRef();

  const handleCampaign = async (file) => {
    setCampaignFileName(file.name);
    setCampAnalysis(null);
    setError(null);
    try {
      const rows = await parseXlsx(file);
      setCampaignData(rows);
    } catch (err) {
      setError("Failed to parse campaign file: " + err.message);
    }
  };

  const handleJob = async (file) => {
    setJobFileName(file.name);
    setJobAnalysis(null);
    setError(null);
    try {
      const rows = await parseXlsx(file);
      setJobData(rows);
    } catch (err) {
      setError("Failed to parse job file: " + err.message);
    }
  };

  const generateReport = () => {
    if (!campaignData) return;
    setLoading(true);
    setError(null);
    setTimeout(() => {
      try {
        setCampAnalysis(analyzeCampaignData(campaignData));
        if (jobData) setJobAnalysis(analyzeJobData(jobData));
        setLoading(false);
      } catch (err) {
        setError("Error analyzing data: " + err.message);
        setLoading(false);
      }
    }, 500);
  };

  const clearAll = () => {
    setCampaignData(null); setCampaignFileName(null);
    setJobData(null); setJobFileName(null);
    setCampAnalysis(null); setJobAnalysis(null);
    setError(null);
  };

  const fmt = (n, d = 2) => typeof n === "number" ? n.toLocaleString(undefined, { minimumFractionDigits: d, maximumFractionDigits: d }) : n;
  const fmtM = (n) => "$" + fmt(n);
  const pctChange = (newVal, oldVal) => {
    if (!oldVal) return null;
    return ((newVal - oldVal) / oldVal * 100);
  };

  const sections = [
    { id: "summary", label: "Executive Summary" },
    { id: "campaigns", label: "Campaign Insights" },
    { id: "highlights", label: "Highlights & Lowlights" },
    { id: "wow", label: "Week-over-Week" },
    { id: "actions", label: "Actions & Recommendations" },
  ];

  return (
    <div className="space-y-6">
      <div className="grid grid-cols-2 gap-6">
        <Card title="Upload Campaign Performance (.xlsx)">
          <div className="border-2 border-dashed border-gray-300 rounded-xl p-8 text-center hover:border-purple-400 transition cursor-pointer"
            onClick={() => campRef.current?.click()}
            onDragOver={e => { e.preventDefault(); e.currentTarget.classList.add("border-purple-400", "bg-purple-50"); }}
            onDragLeave={e => { e.currentTarget.classList.remove("border-purple-400", "bg-purple-50"); }}
            onDrop={e => { e.preventDefault(); e.currentTarget.classList.remove("border-purple-400", "bg-purple-50"); if (e.dataTransfer.files[0]) handleCampaign(e.dataTransfer.files[0]); }}>
            {campaignFileName ? (
              <>
                <div className="text-4xl mb-3">✅</div>
                <p className="text-emerald-700 text-sm font-semibold">{campaignFileName}</p>
                {campaignData && <Badge color="green">Loaded ({campaignData.length} rows)</Badge>}
                <p className="text-gray-500 text-xs mt-2">Click to replace</p>
              </>
            ) : (
              <>
                <div className="text-4xl mb-3">📊</div>
                <p className="text-gray-800 text-sm font-semibold">Campaign Performance Report</p>
                <p className="text-gray-500 text-xs mt-2">Click or drag to upload .xlsx</p>
              </>
            )}
            <input ref={campRef} type="file" accept=".xlsx,.xls" className="hidden" onChange={e => { if (e.target.files[0]) handleCampaign(e.target.files[0]); }} />
          </div>
        </Card>
        <Card title="Upload Job Performance (.xlsx)">
          <div className="border-2 border-dashed border-gray-300 rounded-xl p-8 text-center hover:border-purple-400 transition cursor-pointer"
            onClick={() => jobRef.current?.click()}
            onDragOver={e => { e.preventDefault(); e.currentTarget.classList.add("border-purple-400", "bg-purple-50"); }}
            onDragLeave={e => { e.currentTarget.classList.remove("border-purple-400", "bg-purple-50"); }}
            onDrop={e => { e.preventDefault(); e.currentTarget.classList.remove("border-purple-400", "bg-purple-50"); if (e.dataTransfer.files[0]) handleJob(e.dataTransfer.files[0]); }}>
            {jobFileName ? (
              <>
                <div className="text-4xl mb-3">✅</div>
                <p className="text-emerald-700 text-sm font-semibold">{jobFileName}</p>
                {jobData && <Badge color="green">Loaded ({jobData.length} rows)</Badge>}
                <p className="text-gray-500 text-xs mt-2">Click to replace</p>
              </>
            ) : (
              <>
                <div className="text-4xl mb-3">📋</div>
                <p className="text-gray-800 text-sm font-semibold">Job Performance Report</p>
                <p className="text-gray-500 text-xs mt-2">Click or drag to upload .xlsx (optional)</p>
              </>
            )}
            <input ref={jobRef} type="file" accept=".xlsx,.xls" className="hidden" onChange={e => { if (e.target.files[0]) handleJob(e.target.files[0]); }} />
          </div>
        </Card>
      </div>

      {error && (
        <div className="p-4 bg-red-50 border border-red-200 rounded-xl text-red-700 text-sm font-medium">{error}</div>
      )}

      {campaignData && !campAnalysis && (
        <button onClick={generateReport} disabled={loading}
          className="w-full py-3 px-6 bg-purple-600 text-white font-semibold rounded-xl shadow-lg hover:bg-purple-700 transition-all disabled:opacity-50 disabled:cursor-not-allowed">
          {loading ? (
            <span className="flex items-center justify-center gap-2">
              <svg className="animate-spin h-5 w-5 text-white" viewBox="0 0 24 24"><circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4" fill="none" /><path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4z" /></svg>
              Analyzing Data...
            </span>
          ) : (
            <span>Generate Report{jobData ? " (Campaign + Job Data)" : " (Campaign Data Only)"}</span>
          )}
        </button>
      )}

      {campAnalysis && (
        <button onClick={clearAll}
          className="w-full py-2 px-4 border border-gray-300 text-gray-600 font-medium rounded-xl hover:bg-gray-50 transition">
          Clear & Upload New Files
        </button>
      )}

      {campAnalysis && (
        <>
          <div className="flex flex-wrap gap-2">
            <Tabs tabs={sections} active={activeSection} onChange={setActiveSection} />
          </div>

          {activeSection === "summary" && (
            <Card title="Executive Summary">
              <div className="grid grid-cols-4 gap-6 mb-8">
                <Stat label="Total Spend" value={fmtM(campAnalysis.totalSpend)} color="text-purple-700" />
                <Stat label="Total Clicks" value={campAnalysis.totalClicks.toLocaleString()} />
                <Stat label="Total Applies" value={campAnalysis.totalApplies.toLocaleString()} />
                <Stat label="Apply Starts" value={campAnalysis.totalApplyStarts.toLocaleString()} />
              </div>
              <div className="grid grid-cols-3 gap-6 mb-8">
                <Stat label="Avg CPC" value={fmtM(campAnalysis.totalClicks > 0 ? campAnalysis.totalSpend / campAnalysis.totalClicks : 0)} />
                <Stat label="Avg CPA" value={fmtM(campAnalysis.totalApplies > 0 ? campAnalysis.totalSpend / campAnalysis.totalApplies : 0)} />
                <Stat label="CTA %" value={fmt(campAnalysis.totalClicks > 0 ? (campAnalysis.totalApplies / campAnalysis.totalClicks * 100) : 0) + "%"} color="text-emerald-700" />
              </div>
              <div className="p-5 bg-blue-50 rounded-xl text-sm text-gray-700 border border-blue-200">
                <p className="mb-2">This report covers <strong>{campAnalysis.sortedDays.length} days</strong> of campaign activity ({campAnalysis.sortedDays[0]} to {campAnalysis.sortedDays[campAnalysis.sortedDays.length - 1]}) across <strong>{Object.keys(campAnalysis.groups).length} job groups</strong>.</p>
                <p>The campaigns generated <strong>{campAnalysis.totalApplies.toLocaleString()} applications</strong> from <strong>{campAnalysis.totalClicks.toLocaleString()} clicks</strong>, with a blended CPA of <strong>{fmtM(campAnalysis.totalApplies > 0 ? campAnalysis.totalSpend / campAnalysis.totalApplies : 0)}</strong>.</p>
              </div>
            </Card>
          )}

          {activeSection === "campaigns" && (
            <Card title="Campaign Breakdown by Job Group">
              <div className="overflow-x-auto">
                <table className="w-full text-sm">
                  <thead><tr className="border-b border-gray-200 text-left">
                    <th className="py-3 px-4 text-gray-600 font-semibold">Job Group</th>
                    <th className="py-3 px-4 text-gray-600 font-semibold text-right">Spend</th>
                    <th className="py-3 px-4 text-gray-600 font-semibold text-right">Clicks</th>
                    <th className="py-3 px-4 text-gray-600 font-semibold text-right">Applies</th>
                    <th className="py-3 px-4 text-gray-600 font-semibold text-right">Apply Starts</th>
                    <th className="py-3 px-4 text-gray-600 font-semibold text-right">Avg CPC</th>
                    <th className="py-3 px-4 text-gray-600 font-semibold text-right">Avg CPA</th>
                    <th className="py-3 px-4 text-gray-600 font-semibold text-right">CTA %</th>
                  </tr></thead>
                  <tbody>
                    {Object.entries(campAnalysis.groups).sort((a, b) => b[1].spend - a[1].spend).map(([name, g], idx) => (
                      <tr key={name} className={`border-b border-gray-100 ${idx % 2 === 0 ? 'bg-white' : 'bg-gray-50'} hover:bg-purple-50 transition`}>
                        <td className="py-3 px-4 font-semibold text-gray-900">{name}</td>
                        <td className="py-3 px-4 text-right text-gray-700">{fmtM(g.spend)}</td>
                        <td className="py-3 px-4 text-right text-gray-700">{g.clicks.toLocaleString()}</td>
                        <td className="py-3 px-4 text-right text-gray-700">{g.applies.toLocaleString()}</td>
                        <td className="py-3 px-4 text-right text-gray-700">{g.applyStarts.toLocaleString()}</td>
                        <td className="py-3 px-4 text-right text-gray-700">{fmtM(g.clicks > 0 ? g.spend / g.clicks : 0)}</td>
                        <td className="py-3 px-4 text-right text-gray-700">{fmtM(g.applies > 0 ? g.spend / g.applies : 0)}</td>
                        <td className="py-3 px-4 text-right text-gray-700">{fmt(g.clicks > 0 ? g.applies / g.clicks * 100 : 0)}%</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
              {jobAnalysis && (
                <div className="mt-8">
                  <h4 className="font-semibold text-gray-900 text-sm mb-4">Top Performing Cities</h4>
                  <div className="grid grid-cols-3 gap-4">
                    {Object.entries(jobAnalysis.byCity).sort((a, b) => b[1].applies - a[1].applies).slice(0, 6).map(([city, d]) => (
                      <div key={city} className="p-4 bg-gray-50 rounded-xl border border-gray-200">
                        <div className="font-semibold text-gray-900">{city}</div>
                        <div className="text-xs text-gray-600 mt-2">{d.applies.toLocaleString()} applies | {d.clicks.toLocaleString()} clicks | {fmtM(d.spend)}</div>
                      </div>
                    ))}
                  </div>
                </div>
              )}
            </Card>
          )}

          {activeSection === "highlights" && (
            <div className="grid grid-cols-2 gap-6">
              <Card title="Highlights" className="border-l-4 border-l-emerald-500">
                <div className="space-y-3 text-sm text-gray-700">
                  {Object.entries(campAnalysis.groups).sort((a, b) => b[1].applies - a[1].applies).slice(0, 1).map(([name, g]) => (
                    <div key={name} className="p-4 bg-emerald-50 rounded-xl border border-emerald-200">
                      <strong className="text-emerald-900">{name}</strong> is the top performer with {g.applies.toLocaleString()} applies and a CPA of {fmtM(g.applies > 0 ? g.spend / g.applies : 0)}
                    </div>
                  ))}
                  {(() => {
                    const bestCta = Object.entries(campAnalysis.groups).sort((a, b) => {
                      const ctaA = a[1].clicks > 0 ? a[1].applies / a[1].clicks : 0;
                      const ctaB = b[1].clicks > 0 ? b[1].applies / b[1].clicks : 0;
                      return ctaB - ctaA;
                    })[0];
                    return bestCta ? (
                      <div className="p-4 bg-emerald-50 rounded-xl border border-emerald-200">
                        <strong className="text-emerald-900">{bestCta[0]}</strong> has the best click-to-apply conversion rate at {fmt(bestCta[1].clicks > 0 ? bestCta[1].applies / bestCta[1].clicks * 100 : 0)}%
                      </div>
                    ) : null;
                  })()}
                  <div className="p-4 bg-emerald-50 rounded-xl border border-emerald-200">
                    Strong apply start volume of <strong>{campAnalysis.totalApplyStarts.toLocaleString()}</strong> across all campaigns indicates high candidate intent
                  </div>
                </div>
              </Card>
              <Card title="Lowlights" className="border-l-4 border-l-red-500">
                <div className="space-y-3 text-sm text-gray-700">
                  {Object.entries(campAnalysis.groups).sort((a, b) => {
                    const cpaA = a[1].applies > 0 ? a[1].spend / a[1].applies : Infinity;
                    const cpaB = b[1].applies > 0 ? b[1].spend / b[1].applies : Infinity;
                    return cpaB - cpaA;
                  }).slice(0, 1).map(([name, g]) => (
                    <div key={name} className="p-4 bg-red-50 rounded-xl border border-red-200">
                      <strong className="text-red-900">{name}</strong> has the highest CPA at {fmtM(g.applies > 0 ? g.spend / g.applies : 0)} — review targeting and bid strategy
                    </div>
                  ))}
                  {(() => {
                    const worstCta = Object.entries(campAnalysis.groups).filter(([, g]) => g.clicks > 0).sort((a, b) => {
                      const ctaA = a[1].applies / a[1].clicks;
                      const ctaB = b[1].applies / b[1].clicks;
                      return ctaA - ctaB;
                    })[0];
                    return worstCta ? (
                      <div className="p-4 bg-red-50 rounded-xl border border-red-200">
                        <strong className="text-red-900">{worstCta[0]}</strong> has the lowest CTA% at {fmt(worstCta[1].applies / worstCta[1].clicks * 100)}% — may indicate landing page or audience mismatch
                      </div>
                    ) : null;
                  })()}
                  <div className="p-4 bg-red-50 rounded-xl border border-red-200">
                    Apply completion rate (applies vs apply starts) is {fmt(campAnalysis.totalApplyStarts > 0 ? campAnalysis.totalApplies / campAnalysis.totalApplyStarts * 100 : 0)}% — drop-off in the apply funnel should be investigated
                  </div>
                </div>
              </Card>
            </div>
          )}

          {activeSection === "wow" && (
            <Card title="Week-over-Week Comparison">
              <div className="mb-4 text-sm text-gray-600">
                Period 1: {campAnalysis.week1Days[0]} – {campAnalysis.week1Days[campAnalysis.week1Days.length - 1]} vs Period 2: {campAnalysis.week2Days[0]} – {campAnalysis.week2Days[campAnalysis.week2Days.length - 1]}
              </div>
              <div className="overflow-x-auto mb-6">
                <table className="w-full text-sm">
                  <thead><tr className="border-b border-gray-200 text-left">
                    <th className="py-3 px-4 text-gray-600 font-semibold">Metric</th>
                    <th className="py-3 px-4 text-gray-600 font-semibold text-right">Period 1</th>
                    <th className="py-3 px-4 text-gray-600 font-semibold text-right">Period 2</th>
                    <th className="py-3 px-4 text-gray-600 font-semibold text-right">Change</th>
                  </tr></thead>
                  <tbody>
                    {[
                      { name: "Spend", v1: campAnalysis.week1.spend, v2: campAnalysis.week2.spend, fmt: fmtM },
                      { name: "Clicks", v1: campAnalysis.week1.clicks, v2: campAnalysis.week2.clicks, fmt: v => v.toLocaleString() },
                      { name: "Applies", v1: campAnalysis.week1.applies, v2: campAnalysis.week2.applies, fmt: v => v.toLocaleString() },
                      { name: "Avg CPC", v1: campAnalysis.week1.avgCpc, v2: campAnalysis.week2.avgCpc, fmt: fmtM, inverse: true },
                      { name: "Avg CPA", v1: campAnalysis.week1.avgCpa, v2: campAnalysis.week2.avgCpa, fmt: fmtM, inverse: true },
                    ].map(({ name, v1, v2, fmt: fmtFn, inverse }) => {
                      const chg = pctChange(v2, v1);
                      const isGood = inverse ? (chg !== null && chg < 0) : (chg !== null && chg > 0);
                      return (
                        <tr key={name} className="border-b border-gray-100 hover:bg-gray-50 transition">
                          <td className="py-3 px-4 font-semibold text-gray-900">{name}</td>
                          <td className="py-3 px-4 text-right text-gray-700">{fmtFn(v1)}</td>
                          <td className="py-3 px-4 text-right text-gray-700">{fmtFn(v2)}</td>
                          <td className={`py-3 px-4 text-right font-semibold ${chg === null ? "text-gray-400" : isGood ? "text-emerald-600" : "text-red-600"}`}>
                            {chg === null ? "N/A" : `${chg > 0 ? "+" : ""}${fmt(chg, 1)}%`}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
              <div className="space-y-3">
                <h4 className="font-semibold text-gray-900 text-sm">Possible Reasons for Changes</h4>
                <div className="text-sm text-gray-700 space-y-2">
                  {(() => {
                    const spendChg = pctChange(campAnalysis.week2.spend, campAnalysis.week1.spend);
                    const clickChg = pctChange(campAnalysis.week2.clicks, campAnalysis.week1.clicks);
                    const reasons = [];
                    if (spendChg !== null && Math.abs(spendChg) > 5) {
                      reasons.push(spendChg > 0
                        ? "Increased spend may be driven by higher bid competition or expanded budget allocation."
                        : "Decreased spend could indicate reduced bid aggressiveness or lower publisher inventory availability.");
                    }
                    if (clickChg !== null && Math.abs(clickChg) > 5) {
                      reasons.push(clickChg > 0
                        ? "Higher click volume may reflect improved ad positioning or seasonal demand shifts."
                        : "Lower click volume may be due to weekday vs weekend patterns or publisher traffic fluctuations.");
                    }
                    reasons.push("Day-of-week effects: weekdays typically show higher volumes than weekends.");
                    return reasons.map((r, i) => <p key={i} className="p-3 bg-gray-50 rounded-lg text-gray-700">{r}</p>);
                  })()}
                </div>
              </div>
            </Card>
          )}

          {activeSection === "actions" && (
            <div className="space-y-6">
              <Card title="Actions Joveo Will Take" className="border-l-4 border-l-blue-500">
                <div className="space-y-3 text-sm text-gray-700">
                  {Object.entries(campAnalysis.groups).sort((a, b) => {
                    const cpaA = a[1].applies > 0 ? a[1].spend / a[1].applies : Infinity;
                    const cpaB = b[1].applies > 0 ? b[1].spend / b[1].applies : Infinity;
                    return cpaB - cpaA;
                  }).slice(0, 1).map(([name]) => (
                    <div key={name} className="flex gap-3"><span className="text-blue-600 font-bold flex-shrink-0 pt-1">→</span>
                      <span>Review bid strategy for <strong>{name}</strong> to optimize CPA—consider tightening targeting or reducing max bid</span>
                    </div>
                  ))}
                  <div className="flex gap-3"><span className="text-blue-600 font-bold flex-shrink-0 pt-1">→</span>
                    <span>Analyze apply funnel drop-off between apply starts and completed applies to identify UX friction points</span>
                  </div>
                  <div className="flex gap-3"><span className="text-blue-600 font-bold flex-shrink-0 pt-1">→</span>
                    <span>Evaluate publisher-level performance to reallocate budget from underperforming to top-converting sources</span>
                  </div>
                  <div className="flex gap-3"><span className="text-blue-600 font-bold flex-shrink-0 pt-1">→</span>
                    <span>Test new creative/job title variations for lower-performing job groups to improve CTR and CTA</span>
                  </div>
                  <div className="flex gap-3"><span className="text-blue-600 font-bold flex-shrink-0 pt-1">→</span>
                    <span>Schedule mid-month check-in to assess impact of optimizations and adjust budget pacing</span>
                  </div>
                </div>
              </Card>

              <Card title="Recommendations for Head of Talent Acquisition" className="border-l-4 border-l-purple-500">
                <div className="space-y-4 text-sm text-gray-700">
                  <div className="p-4 bg-purple-50 rounded-xl border border-purple-200">
                    <strong className="text-purple-900">1. Double Down on High-Performing Regions:</strong> Allocate additional budget to top-converting cities/regions identified in the campaign data. Geographic targeting adjustments could improve overall ROI by 15-25%.
                  </div>
                  <div className="p-4 bg-purple-50 rounded-xl border border-purple-200">
                    <strong className="text-purple-900">2. Improve Apply Completion Rate:</strong> The gap between apply starts and completed applies suggests friction in the application process. Review the landing page experience and simplify required fields to improve conversion.
                  </div>
                  <div className="p-4 bg-purple-50 rounded-xl border border-purple-200">
                    <strong className="text-purple-900">3. Diversify Publisher Mix:</strong> Reducing dependency on a single publisher channel will improve resilience and potentially discover lower-cost sources of quality candidates.
                  </div>
                  <div className="p-4 bg-purple-50 rounded-xl border border-purple-200">
                    <strong className="text-purple-900">4. Set Up Quality Feedback Loop:</strong> Track downstream metrics (interview rates, hire rates) by source to optimize not just for volume but for quality of hires. This data will enable Joveo to further refine bid algorithms.
                  </div>
                </div>
              </Card>
            </div>
          )}
        </>
      )}
    </div>
  );
};

// ══════════════════════════════════════════════════
//  MAIN APP
// ══════════════════════════════════════════════════
export default function App() {
  const [workflow, setWorkflow] = useState("overview");

  const workflows = [
    { id: "overview", label: "Client Overview", icon: "👤", desc: "Select a client and get business context + Joveo value prop" },
    { id: "monthly", label: "Monthly Performance", icon: "📄", desc: "Upload CSV for client-facing and internal publisher reports" },
    { id: "campaign", label: "Campaign & Job Analysis", icon: "📊", desc: "Upload XLSX files for comprehensive campaign insights" },
  ];

  return (
    <div className="min-h-screen bg-white">
      {/* Header */}
      <div className="bg-gradient-to-r from-gray-900 via-gray-800 to-gray-900 text-white px-8 py-6">
        <div className="max-w-7xl mx-auto">
          <h1 className="text-3xl font-bold tracking-tight">Client Call Prep Tool</h1>
          <p className="text-gray-300 text-sm mt-2 font-medium">Prepare for client discussions with data-driven insights</p>
        </div>
      </div>

      {/* Workflow Selector - Pill-shaped tabs */}
      <div className="max-w-7xl mx-auto px-8 -mt-3 relative z-10">
        <div className="flex gap-3">
          {workflows.map(w => (
            <button key={w.id} onClick={() => setWorkflow(w.id)}
              className={`px-6 py-3 rounded-full font-semibold text-sm transition-all ${workflow === w.id
                ? "bg-purple-600 text-white shadow-lg"
                : "bg-white text-gray-700 border border-gray-200 hover:border-gray-300 shadow-sm"}`}>
              <span className="mr-2">{w.icon}</span>{w.label}
            </button>
          ))}
        </div>
      </div>

      {/* Content */}
      <div className="max-w-7xl mx-auto px-8 py-8">
        {/* Render all three workflows but only show the active one */}
        <div style={{ display: workflow === "overview" ? "block" : "none" }}>
          <ClientOverview />
        </div>
        <div style={{ display: workflow === "monthly" ? "block" : "none" }}>
          <MonthlyPerformance />
        </div>
        <div style={{ display: workflow === "campaign" ? "block" : "none" }}>
          <CampaignJobAnalysis />
        </div>
      </div>

      {/* Footer */}
      <div className="text-center py-6 text-xs text-gray-500 border-t border-gray-100">
        Joveo CSM Tool for Client Call Preparation
      </div>
    </div>
  );
}
