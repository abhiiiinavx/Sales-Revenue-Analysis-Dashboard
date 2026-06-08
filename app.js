    const fmtCurrency = new Intl.NumberFormat("en-US", { style: "currency", currency: "USD", maximumFractionDigits: 0 });
    const fmtNumber = new Intl.NumberFormat("en-US");
    const colors = ["#007c89", "#2e8b57", "#b7791f", "#2f6fb3", "#6b5ca5", "#b94646"];
    const products = [
      ["Aero Bottle", "Accessories", 34, 16], ["Core Hoodie", "Apparel", 72, 33],
      ["Pulse Trainer", "Footwear", 128, 64], ["Stride Sock Pack", "Apparel", 18, 7],
      ["Summit Backpack", "Accessories", 96, 42], ["Desk Dock Pro", "Electronics", 184, 96],
      ["Focus Lamp", "Home", 89, 39], ["Travel Mug", "Home", 28, 11],
      ["Run Jacket", "Apparel", 118, 58], ["Trail Shoe", "Footwear", 142, 71],
      ["Noise Pods", "Electronics", 156, 79], ["Yoga Mat", "Fitness", 46, 18]
    ];
    const regions = ["East", "West", "North", "South", "Central"];
    const channels = ["Online", "Retail", "Partner", "Wholesale"];
    let rows = makeSampleRows();

    const el = id => document.getElementById(id);
    const state = {
      region: "All", category: "All", channel: "All", search: "", from: "", to: ""
    };

    document.querySelectorAll(".tab").forEach(btn => btn.addEventListener("click", () => {
      document.querySelectorAll(".tab").forEach(x => x.classList.remove("active"));
      btn.classList.add("active");
      ["file", "paste", "database"].forEach(tab => el("tab-" + tab).classList.toggle("hidden", tab !== btn.dataset.tab));
    }));

    el("fileInput").addEventListener("change", handleFile);
    el("pasteBtn").addEventListener("click", () => loadText(el("pasteBox").value, "pasted rows"));
    el("dbBtn").addEventListener("click", () => loadText(el("dbBox").value, "database export"));
    el("sampleBtn").addEventListener("click", () => { rows = makeSampleRows(); setupFilters(); render(); setStatus("Loaded sample sales data."); });
    el("csvBtn").addEventListener("click", exportCsv);
    el("resetBtn").addEventListener("click", resetFilters);
    el("clearSearch").addEventListener("click", () => { el("productSearch").value = ""; state.search = ""; render(); });
    ["regionFilter", "categoryFilter", "channelFilter", "dateFrom", "dateTo", "productSearch"].forEach(id => {
      el(id).addEventListener("input", () => {
        state.region = el("regionFilter").value;
        state.category = el("categoryFilter").value;
        state.channel = el("channelFilter").value;
        state.from = el("dateFrom").value;
        state.to = el("dateTo").value;
        state.search = el("productSearch").value.trim().toLowerCase();
        render();
      });
    });

    setupFilters();
    render();

    function makeSampleRows() {
      const out = [];
      const start = new Date("2025-01-01T00:00:00");
      for (let i = 0; i < 420; i++) {
        const product = products[(i * 7 + Math.floor(i / 5)) % products.length];
        const date = new Date(start);
        date.setDate(start.getDate() + i * 3);
        const season = 1 + Math.sin(i / 18) * .18;
        const promo = i % 37 === 0 ? .82 : 1;
        const units = Math.max(1, Math.round((8 + (i % 11) + (i % 5)) * season * (i % 23 === 0 ? 2.2 : 1)));
        const unitPrice = Math.round(product[2] * promo);
        const cost = product[3];
        out.push({
          date: date.toISOString().slice(0, 10),
          product: product[0],
          category: product[1],
          region: regions[(i + Math.floor(i / 9)) % regions.length],
          channel: channels[(i * 3 + Math.floor(i / 13)) % channels.length],
          units,
          unitPrice,
          cost,
          revenue: units * unitPrice,
          margin: units * (unitPrice - cost)
        });
      }
      return out;
    }

    async function handleFile(event) {
      const file = event.target.files[0];
      if (!file) return;
      const ext = file.name.split(".").pop().toLowerCase();
      try {
        if (ext === "csv") {
          loadText(await file.text(), file.name);
          return;
        }
        if (!window.XLSX) {
          setStatus("Excel import needs the SheetJS library. Save as CSV or connect to the internet and retry.", true);
          return;
        }
        const data = await file.arrayBuffer();
        const workbook = XLSX.read(data);
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        const json = XLSX.utils.sheet_to_json(sheet, { defval: "" });
        loadRows(json, file.name);
      } catch (error) {
        setStatus("Could not import file: " + error.message, true);
      }
    }

    function loadText(text, source) {
      if (!text.trim()) {
        setStatus("Nothing to import yet.", true);
        return;
      }
      try {
        const parsed = text.trim().startsWith("[") ? JSON.parse(text) : parseCsv(text);
        loadRows(parsed, source);
      } catch (error) {
        setStatus("Import failed: " + error.message, true);
      }
    }

    function loadRows(input, source) {
      const normalized = input.map(normalizeRow).filter(Boolean);
      if (!normalized.length) throw new Error("No valid rows found.");
      rows = normalized;
      setupFilters();
      render();
      setStatus(`Imported ${fmtNumber.format(rows.length)} rows from ${source}.`);
    }

    function normalizeRow(row) {
      const get = names => {
        for (const name of names) {
          const key = Object.keys(row).find(k => cleanKey(k) === cleanKey(name));
          if (key !== undefined && row[key] !== "") return row[key];
        }
        return "";
      };
      const units = num(get(["units", "quantity", "qty"]));
      const unitPrice = num(get(["unitPrice", "unit_price", "price", "sales_price"]));
      const revenue = num(get(["revenue", "sales", "total_sales", "amount"])) || units * unitPrice;
      const cost = num(get(["cost", "unitCost", "unit_cost", "cogs"])) || unitPrice * .55;
      const margin = num(get(["margin", "profit", "gross_margin"])) || revenue - units * cost;
      const date = toDateString(get(["date", "order_date", "orderDate", "month"]));
      const product = String(get(["product", "product_name", "item", "sku"]) || "Unknown Product").trim();
      if (!date || !product || !revenue) return null;
      return {
        date,
        product,
        category: String(get(["category", "product_category", "family"]) || "Uncategorized").trim(),
        region: String(get(["region", "market", "territory"]) || "Unassigned").trim(),
        channel: String(get(["channel", "sales_channel", "source"]) || "Unassigned").trim(),
        units: units || Math.max(1, Math.round(revenue / Math.max(unitPrice, 1))),
        unitPrice: unitPrice || revenue / Math.max(units, 1),
        cost,
        revenue,
        margin
      };
    }

    function parseCsv(text) {
      const lines = text.replace(/\r/g, "").split("\n").filter(Boolean);
      const rows = lines.map(line => {
        const cells = [];
        let current = "";
        let quoted = false;
        for (let i = 0; i < line.length; i++) {
          const char = line[i];
          if (char === '"' && line[i + 1] === '"') { current += '"'; i++; }
          else if (char === '"') quoted = !quoted;
          else if (char === "," && !quoted) { cells.push(current); current = ""; }
          else current += char;
        }
        cells.push(current);
        return cells.map(x => x.trim());
      });
      const headers = rows.shift();
      return rows.map(cells => Object.fromEntries(headers.map((h, i) => [h, cells[i] || ""])));
    }

    function setupFilters() {
      const dates = rows.map(r => r.date).sort();
      el("dateFrom").value = dates[0] || "";
      el("dateTo").value = dates[dates.length - 1] || "";
      state.from = el("dateFrom").value;
      state.to = el("dateTo").value;
      fillSelect("regionFilter", unique(rows.map(r => r.region)));
      fillSelect("categoryFilter", unique(rows.map(r => r.category)));
      fillSelect("channelFilter", unique(rows.map(r => r.channel)));
      state.region = state.category = state.channel = "All";
      state.search = "";
      el("productSearch").value = "";
    }

    function fillSelect(id, values) {
      el(id).innerHTML = ["All", ...values].map(v => `<option>${escapeHtml(v)}</option>`).join("");
    }

    function resetFilters() {
      setupFilters();
      render();
    }

    function filteredRows() {
      return rows.filter(r =>
        (!state.from || r.date >= state.from) &&
        (!state.to || r.date <= state.to) &&
        (state.region === "All" || r.region === state.region) &&
        (state.category === "All" || r.category === state.category) &&
        (state.channel === "All" || r.channel === state.channel) &&
        (!state.search || r.product.toLowerCase().includes(state.search))
      );
    }

    function render() {
      const data = filteredRows();
      const previous = previousPeriodRows(data);
      renderKpis(data, previous);
      renderTrend(data);
      renderTopProducts(data);
      renderCategory(data);
      renderRegion(data);
      renderTable(data);
      el("rowCount").textContent = `${fmtNumber.format(data.length)} rows`;
    }

    function renderKpis(data, previous) {
      const totals = summarize(data);
      const prev = summarize(previous);
      const cards = [
        ["Total Revenue", fmtCurrency.format(totals.revenue), delta(totals.revenue, prev.revenue)],
        ["Total Sales", fmtNumber.format(totals.units) + " units", delta(totals.units, prev.units)],
        ["Orders", fmtNumber.format(data.length), delta(data.length, previous.length)],
        ["Avg Order Value", fmtCurrency.format(totals.revenue / Math.max(data.length, 1)), delta(totals.revenue / Math.max(data.length, 1), prev.revenue / Math.max(previous.length, 1))],
        ["Gross Margin", pct(totals.margin / Math.max(totals.revenue, 1)), delta(totals.margin / Math.max(totals.revenue, 1), prev.margin / Math.max(prev.revenue, 1), true)]
      ];
      el("kpis").innerHTML = cards.map(([label, value, change]) => `
        <article class="kpi">
          <div class="label">${label}</div>
          <div class="value">${value}</div>
          <div class="delta ${change.startsWith("-") ? "negative" : ""}">${change} vs prior period</div>
        </article>
      `).join("");
    }

    function renderTrend(data) {
      const grouped = groupBy(data, r => r.date.slice(0, 7));
      const points = Object.entries(grouped).sort().map(([month, rows]) => ({ label: month, revenue: sum(rows, "revenue"), orders: rows.length }));
      lineChart(el("trendChart"), points, "revenue");
    }

    function renderTopProducts(data) {
      const ranked = Object.entries(groupBy(data, r => r.product))
        .map(([name, items]) => ({ name, revenue: sum(items, "revenue") }))
        .sort((a, b) => b.revenue - a.revenue).slice(0, 8);
      const max = Math.max(...ranked.map(r => r.revenue), 1);
      el("topProducts").innerHTML = ranked.length ? ranked.map((r, i) => `
        <div class="bar-row">
          <strong title="${escapeHtml(r.name)}">${escapeHtml(r.name)}</strong>
          <div class="bar-track"><div class="bar-fill" style="width:${r.revenue / max * 100}%; background:${colors[i % colors.length]}"></div></div>
          <span>${fmtCurrency.format(r.revenue)}</span>
        </div>
      `).join("") : `<div class="mini">No matching products.</div>`;
    }

    function renderCategory(data) {
      const items = Object.entries(groupBy(data, r => r.category))
        .map(([label, rows]) => ({ label, value: sum(rows, "revenue") }))
        .sort((a, b) => b.value - a.value);
      barChart(el("categoryChart"), items);
    }

    function renderRegion(data) {
      const items = Object.entries(groupBy(data, r => r.region))
        .map(([label, rows]) => ({ label, value: sum(rows, "revenue") }))
        .sort((a, b) => b.value - a.value);
      donutChart(el("regionChart"), items);
    }

    function renderTable(data) {
      el("detailRows").innerHTML = data.slice(0, 120).map(r => `
        <tr>
          <td>${r.date}</td><td>${escapeHtml(r.product)}</td><td>${escapeHtml(r.category)}</td>
          <td>${escapeHtml(r.region)}</td><td>${escapeHtml(r.channel)}</td>
          <td>${fmtNumber.format(r.units)}</td><td>${fmtCurrency.format(r.revenue)}</td><td>${fmtCurrency.format(r.margin)}</td>
        </tr>
      `).join("");
    }

    function lineChart(svg, points, key) {
      const w = svg.clientWidth || 760, h = svg.clientHeight || 320;
      const pad = { l: 58, r: 18, t: 24, b: 42 };
      const max = Math.max(...points.map(p => p[key]), 1);
      const x = i => pad.l + (points.length === 1 ? 0 : i * (w - pad.l - pad.r) / (points.length - 1));
      const y = v => h - pad.b - v / max * (h - pad.t - pad.b);
      const path = points.map((p, i) => `${i ? "L" : "M"}${x(i)},${y(p[key])}`).join(" ");
      const area = `${path} L${x(points.length - 1)},${h - pad.b} L${pad.l},${h - pad.b} Z`;
      svg.setAttribute("viewBox", `0 0 ${w} ${h}`);
      svg.innerHTML = `
        <line x1="${pad.l}" y1="${h-pad.b}" x2="${w-pad.r}" y2="${h-pad.b}" stroke="#d8e0e7"/>
        <line x1="${pad.l}" y1="${pad.t}" x2="${pad.l}" y2="${h-pad.b}" stroke="#d8e0e7"/>
        <path d="${area}" fill="#dcefed"></path>
        <path d="${path}" fill="none" stroke="#007c89" stroke-width="3"></path>
        ${points.map((p, i) => `<circle cx="${x(i)}" cy="${y(p[key])}" r="4" fill="#007c89"><title>${p.label}: ${fmtCurrency.format(p[key])}</title></circle>`).join("")}
        ${points.filter((_, i) => i % Math.ceil(points.length / 6 || 1) === 0).map((p, i, arr) => {
          const idx = points.indexOf(p);
          return `<text x="${x(idx)}" y="${h-14}" text-anchor="middle" font-size="11" fill="#607181">${p.label.slice(5)}</text>`;
        }).join("")}
        <text x="8" y="18" font-size="11" fill="#607181">${fmtCurrency.format(max)}</text>
      `;
    }

    function barChart(svg, items) {
      const w = svg.clientWidth || 600, h = svg.clientHeight || 255;
      const pad = { l: 120, r: 22, t: 16, b: 28 };
      const max = Math.max(...items.map(i => i.value), 1);
      const rowH = (h - pad.t - pad.b) / Math.max(items.length, 1);
      svg.setAttribute("viewBox", `0 0 ${w} ${h}`);
      svg.innerHTML = items.map((item, i) => {
        const y = pad.t + i * rowH + 7;
        const bw = item.value / max * (w - pad.l - pad.r);
        return `
          <text x="0" y="${y + 13}" font-size="12" fill="#16202a">${escapeHtml(item.label)}</text>
          <rect x="${pad.l}" y="${y}" width="${w - pad.l - pad.r}" height="16" rx="8" fill="#e7edf1"></rect>
          <rect x="${pad.l}" y="${y}" width="${bw}" height="16" rx="8" fill="${colors[i % colors.length]}"></rect>
          <text x="${pad.l + bw + 6}" y="${y + 13}" font-size="11" fill="#607181">${fmtCurrency.format(item.value)}</text>
        `;
      }).join("");
    }

    function donutChart(svg, items) {
      const w = svg.clientWidth || 420, h = svg.clientHeight || 255;
      const cx = 120, cy = h / 2, radius = 78, inner = 46;
      const total = Math.max(sum(items, "value"), 1);
      let angle = -Math.PI / 2;
      svg.setAttribute("viewBox", `0 0 ${w} ${h}`);
      const slices = items.map((item, i) => {
        const next = angle + item.value / total * Math.PI * 2;
        const d = arcPath(cx, cy, radius, inner, angle, next);
        angle = next;
        return `<path d="${d}" fill="${colors[i % colors.length]}"><title>${item.label}: ${pct(item.value / total)}</title></path>`;
      }).join("");
      const legend = items.map((item, i) => `
        <g transform="translate(235 ${28 + i * 30})">
          <rect width="12" height="12" rx="3" fill="${colors[i % colors.length]}"></rect>
          <text x="20" y="11" font-size="12" fill="#16202a">${escapeHtml(item.label)} ${pct(item.value / total)}</text>
        </g>
      `).join("");
      svg.innerHTML = slices + `<text x="${cx}" y="${cy - 4}" text-anchor="middle" font-size="18" font-weight="800" fill="#16202a">${items.length}</text><text x="${cx}" y="${cy + 16}" text-anchor="middle" font-size="11" fill="#607181">regions</text>` + legend;
    }

    function arcPath(cx, cy, r, inner, start, end) {
      const large = end - start > Math.PI ? 1 : 0;
      const a = polar(cx, cy, r, start), b = polar(cx, cy, r, end);
      const c = polar(cx, cy, inner, end), d = polar(cx, cy, inner, start);
      return `M ${a.x} ${a.y} A ${r} ${r} 0 ${large} 1 ${b.x} ${b.y} L ${c.x} ${c.y} A ${inner} ${inner} 0 ${large} 0 ${d.x} ${d.y} Z`;
    }

    function polar(cx, cy, r, angle) {
      return { x: cx + r * Math.cos(angle), y: cy + r * Math.sin(angle) };
    }

    function previousPeriodRows(data) {
      if (!data.length || !state.from || !state.to) return [];
      const from = new Date(state.from), to = new Date(state.to);
      const days = Math.max(1, Math.round((to - from) / 86400000));
      const prevTo = new Date(from); prevTo.setDate(prevTo.getDate() - 1);
      const prevFrom = new Date(prevTo); prevFrom.setDate(prevFrom.getDate() - days);
      const a = prevFrom.toISOString().slice(0, 10), b = prevTo.toISOString().slice(0, 10);
      return rows.filter(r => r.date >= a && r.date <= b);
    }

    function summarize(data) {
      return { revenue: sum(data, "revenue"), units: sum(data, "units"), margin: sum(data, "margin") };
    }

    function delta(current, prior, ratio = false) {
      if (!prior) return "+0%";
      const change = (current - prior) / Math.abs(prior);
      return `${change >= 0 ? "+" : ""}${ratio ? (change * 100).toFixed(1) : Math.round(change * 100)}%`;
    }

    function exportCsv() {
      const data = filteredRows();
      const headers = ["date", "product", "category", "region", "channel", "units", "unitPrice", "cost", "revenue", "margin"];
      const csv = [headers.join(","), ...data.map(r => headers.map(h => csvCell(r[h])).join(","))].join("\n");
      const blob = new Blob([csv], { type: "text/csv" });
      const link = document.createElement("a");
      link.href = URL.createObjectURL(blob);
      link.download = "filtered-sales-revenue.csv";
      link.click();
      URL.revokeObjectURL(link.href);
    }

    function setStatus(message, isError = false) {
      el("status").textContent = message;
      el("status").style.color = isError ? "#ffd0d0" : "#dfecee";
    }

    function cleanKey(value) { return String(value).toLowerCase().replace(/[^a-z0-9]/g, ""); }
    function unique(values) { return [...new Set(values)].sort(); }
    function sum(items, key) { return items.reduce((total, item) => total + Number(item[key] || 0), 0); }
    function groupBy(items, fn) { return items.reduce((acc, item) => ((acc[fn(item)] ||= []).push(item), acc), {}); }
    function num(value) { return Number(String(value || "").replace(/[$,%\s]/g, "")) || 0; }
    function pct(value) { return (value * 100).toFixed(1) + "%"; }
    function toDateString(value) {
      if (value instanceof Date) return value.toISOString().slice(0, 10);
      if (typeof value === "number") return new Date(Math.round((value - 25569) * 86400 * 1000)).toISOString().slice(0, 10);
      const date = new Date(value);
      return Number.isNaN(date.getTime()) ? "" : date.toISOString().slice(0, 10);
    }
    function escapeHtml(value) {
      return String(value).replace(/[&<>"']/g, char => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[char]));
    }
    function csvCell(value) {
      const text = String(value ?? "");
      return /[",\n]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
    }
