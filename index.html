<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Sunshine Islands Bus App</title>
  <script src="https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js"></script>
  <style>
    :root {
      --red: #d1121d;
      --bg: #f4f4f6;
      --card: #ffffff;
      --text: #222222;
      --border: #dddddd;
    }
    * { box-sizing: border-box; font-family: Helvetica, Arial, sans-serif; }
    body { margin: 0; background: #222222; display: flex; justify-content: center; padding: 16px; }
    .app { width: 100%; max-width: 460px; background: var(--bg); border-radius: 8px; overflow: hidden; box-shadow: 0 8px 24px rgba(0,0,0,0.35); }
    header { background: var(--red); color: #fff; padding: 12px 14px; display: flex; justify-content: space-between; align-items: center; font-weight: bold; }
    .nav-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 8px; padding: 10px; }
    .nav-btn { background: var(--card); border: 1px solid var(--border); border-radius: 6px; padding: 8px; font-weight: bold; cursor: pointer; color: var(--text); }
    .nav-btn.active { border-color: var(--red); color: var(--red); }
    .page { display: none; padding: 0 10px 14px; }
    .page.active { display: block; }
    .card { background: var(--card); border: 1px solid var(--border); border-radius: 6px; padding: 10px; margin-bottom: 8px; }
    .row { display: flex; gap: 8px; align-items: center; flex-wrap: wrap; margin-bottom: 8px; position: relative; }
    input, select, button { padding: 7px 9px; border: 1px solid #bbb; border-radius: 5px; font-size: 13px; }
    input[type="text"] { flex: 1; }
    .primary-btn { background: var(--red); color: #fff; border: none; font-weight: bold; cursor: pointer; }
    .badge { display: inline-block; font-size: 11px; padding: 2px 6px; border-radius: 4px; background: #eef2f5; color: #333; margin-left: 6px; }
    .status-note { font-size: 11px; color: #555; margin-bottom: 6px; }
    .dropdown-list { border: 1px solid var(--red); background: #fff; border-radius: 5px; max-height: 150px; overflow-y: auto; margin-top: -4px; margin-bottom: 8px; }
    .dropdown-item { padding: 6px 10px; cursor: pointer; font-size: 13px; }
    .dropdown-item:hover { background: #ffeaea; }
    .stop-line { font-size: 13px; padding: 4px 0; border-bottom: 1px solid #f0f0f0; display: flex; justify-content: space-between; }
    .map-img { max-width: 100%; height: auto; border-radius: 4px; }

    /* Checkbox Dropdown Menu */
    .chk-dd { position: relative; display: inline-block; }
    .chk-dd-btn { background: #fff; border: 1px solid #bbb; border-radius: 5px; padding: 6px 10px; font-size: 13px; font-weight: bold; cursor: pointer; color: var(--text); }
    .chk-dd-menu {
      display: none;
      position: absolute;
      top: 100%;
      left: 0;
      margin-top: 3px;
      z-index: 30;
      background: #fff;
      border: 1px solid var(--red);
      border-radius: 6px;
      min-width: 185px;
      max-height: 220px;
      overflow-y: auto;
      box-shadow: 0 6px 16px rgba(0,0,0,0.2);
      padding: 6px 8px;
    }
    .chk-dd-menu.open { display: block; }
    .chk-dd-option { display: flex; align-items: center; gap: 6px; padding: 4px 2px; font-size: 13px; cursor: pointer; }
  </style>
</head>
<body>
  <div class="app">
    <header>
      <span id="clock">00:00:00</span>
      <span id="appTitle">Sunshine Islands Bus App</span>
      <button id="langBtn" onclick="toggleLang()" style="padding:3px 8px;font-weight:bold;cursor:pointer;">ZH</button>
    </header>

    <div class="nav-grid">
      <button class="nav-btn active" id="tabRoutesBtn" onclick="showPage('routes')">🚌 Routes</button>
      <button class="nav-btn" id="tabNaviBtn" onclick="showPage('navi')">🧭 Navi</button>
      <button class="nav-btn" id="tabMapBtn" onclick="showPage('map')">🗺️ Map</button>
    </div>

    <!-- ROUTES PAGE -->
    <div id="page-routes" class="page active">
      <div class="card">
        <div class="status-note" id="excelStatus">Loading Data Excel.xlsx...</div>
        <div class="row">
          <input type="text" id="routeSearch" placeholder="Search route or stop..." oninput="renderRoutes()" />
        </div>
        <div class="row">
          <div class="chk-dd" id="condDdRoutes">
            <button type="button" class="chk-dd-btn" id="condBtnRoutes" onclick="toggleCondMenu('routes', event)">Condition ▾</button>
            <div class="chk-dd-menu" id="condMenuRoutes"></div>
          </div>
          <label><input type="checkbox" id="chkDeletedRoutes" onchange="renderRoutes()" /> <span id="lblDeleted1">Show Deleted Routes</span></label>
        </div>
      </div>
      <div id="routesList"></div>
    </div>

    <!-- NAVI PAGE -->
    <div id="page-navi" class="page">
      <div class="card">
        <div class="row"><label id="lblOrigin">Origin Stop</label></div>
        <div class="row"><select id="naviOrigin" style="width:100%;"></select></div>

        <div class="row"><label id="lblDest">Destination Stop (type first syllable)</label></div>
        <div class="row">
          <input type="text" id="naviDestInput" placeholder="Type syllable e.g. Cen / Tri / 中..." oninput="onDestInput()" onfocus="onDestFocus()" />
        </div>
        <div id="destDropdown" class="dropdown-list" style="display:none;"></div>

        <div class="row">
          <label id="lblDep">Dep (HH:MM):</label>
          <input type="text" id="naviDep" value="08:00" style="max-width:85px;" />
          <label><input type="checkbox" id="chkDeletedNavi" onchange="runNavi()" /> <span id="lblDeleted2">Show Deleted Routes</span></label>
        </div>

        <div class="row">
          <div class="chk-dd" id="condDdNavi">
            <button type="button" class="chk-dd-btn" id="condBtnNavi" onclick="toggleCondMenu('navi', event)">Condition ▾</button>
            <div class="chk-dd-menu" id="condMenuNavi"></div>
          </div>
          <button class="primary-btn" onclick="runNavi()">🔍 Find Routes</button>
          <select id="naviSort" onchange="runNavi()">
            <option value="time">⚡ Fastest</option>
            <option value="fare">💰 Cheapest</option>
          </select>
        </div>
      </div>
      <div id="naviResults"></div>
    </div>

    <!-- MAP PAGE -->
    <div id="page-map" class="page">
      <div class="card">
        <div class="row">
          <label>Zoom: <input type="range" id="mapZoom" min="30" max="150" value="100" oninput="updateMapZoom()" /></label>
        </div>
        <img id="mapImg" class="map-img" src="map.jpg" onerror="this.src='map.png'" alt="Sunshine Islands Map" />
      </div>
    </div>
  </div>

  <script>
    let lang = "EN";
    const conditionOptions = ["Marathon", "Strong Wind", "Typhoon"];
    let selectedConditions = new Set();

    let stopsData = [
      { route_code: "148E", stop_order: 1, stop_english_name: "Triple Tower", stop_chinese_name: "三塔", boarding_fare: 12.1, offset: 0, condition: "Normal" },
      { route_code: "148E", stop_order: 2, stop_english_name: "Central Bridge", stop_chinese_name: "中環橋", boarding_fare: 12.1, offset: 8, condition: "Normal" },
      { route_code: "148E", stop_order: 3, stop_english_name: "Northern Interchange", stop_chinese_name: "北環轉車站", boarding_fare: 12.1, offset: 14, condition: "Normal" },
      { route_code: "148E", stop_order: 1, stop_english_name: "Triple Tower", stop_chinese_name: "三塔", boarding_fare: 12.1, offset: 0, condition: "Strong Wind" },
      { route_code: "148E", stop_order: 2, stop_english_name: "Central Bridge", stop_chinese_name: "中環橋", boarding_fare: 12.1, offset: 8, condition: "Strong Wind" },
      { route_code: "S148E", stop_order: 1, stop_english_name: "Central Bridge", stop_chinese_name: "中環橋", boarding_fare: 10.0, offset: 0, condition: "Strong Wind" },
      { route_code: "S148E", stop_order: 2, stop_english_name: "Northern Interchange", stop_chinese_name: "北環轉車站", boarding_fare: 10.0, offset: 9, condition: "Strong Wind" },
      { route_code: "N961", stop_order: 1, stop_english_name: "Northern Interchange", stop_chinese_name: "北環轉車站", boarding_fare: 14.0, offset: 0, condition: "" },
      { route_code: "N961", stop_order: 2, stop_english_name: "Rainbow", stop_chinese_name: "彩虹", boarding_fare: 14.0, offset: 11, condition: "" },
      { route_code: "261X", stop_order: 1, stop_english_name: "Triple Tower", stop_chinese_name: "三塔", boarding_fare: 8.0, offset: 0, condition: "Deleted" },
      { route_code: "261X", stop_order: 2, stop_english_name: "Rainbow", stop_chinese_name: "彩虹", boarding_fare: 8.0, offset: 15, condition: "Deleted" }
    ];

    let timetableData = [
      { route_code: "370W, Y370", departure_time: "06:10:00", interval: "13" },
      { route_code: "370W, Y370", departure_time: "15:00:00", interval: "10+12" },
      { route_code: "370W, Y370", departure_time: "22:20, 22:21", interval: "12, 13" },
      { route_code: "42AS", departure_time: "07:00:00", interval: "6, 10" },
      { route_code: "73SS", departure_time: "14:30:00", interval: "5+7" }
    ];

    let interchangeRules = [
      { zone: "z7", from: "148", to: "180", fee: 4.0 },
      { zone: "northern", from: "148", to: "270", fee: 3.5 }
    ];

    let conditionRules = {
      "Marathon": [
        { routes: "370AE", act: "Change", changedTo: ["370AEM"] },
        { routes: "370, 370B", act: "Change", changedTo: ["Y370"] },
        { routes: "25S", act: "Change", changedTo: ["25YS"] },
        { routes: "140", act: "Change", changedTo: ["240A"] },
        { routes: "141P", act: "Cancel", changedTo: [] },
        { routes: "142", act: "Change", changedTo: ["242A"] },
        { routes: "148", act: "Change", changedTo: ["248A"] },
        { routes: "171", act: "Change", changedTo: ["471"] },
        { routes: "246X", act: "Cancel", changedTo: [] },
        { routes: "473", act: "Change", changedTo: ["473A"] },
        { routes: "N146", act: "Change", changedTo: ["N246A"] },
        { routes: "N171W", act: "Change", changedTo: ["N171WM"] },
        { routes: "N171E", act: "Change", changedTo: ["N171EM"] },
        { routes: "Other routes", act: "Normal", changedTo: [] }
      ],
      "Strong Wind": [
        { routes: "25", act: "Change", changedTo: ["25Y"] },
        { routes: "25R", act: "Change", changedTo: ["25R", "S25R"] },
        { routes: "141P", act: "Change", changedTo: ["141P", "S141P"] },
        { routes: "148", act: "Change", changedTo: ["148", "S148"] },
        { routes: "360", act: "Change", changedTo: ["360"] },
        { routes: "370B", act: "Change", changedTo: ["Y370"] },
        { routes: "370A", act: "Cancel", changedTo: [] },
        { routes: "370", act: "Change", changedTo: ["370"] },
        { routes: "Other routes", act: "Normal", changedTo: [] }
      ],
      "Typhoon": [
        { routes: "21", act: "Change", changedTo: ["Y21"] },
        { routes: "42", act: "Change", changedTo: ["Y42"] },
        { routes: "74A", act: "Change", changedTo: ["Y74"] },
        { routes: "370", act: "Change", changedTo: ["Y370"] },
        { routes: "Other routes", act: "Cancel", changedTo: [] }
      ]
    };

    function splitTokens(val) {
      return String(val || "")
        .split(/[,/]/)
        .map(s => s.trim().toUpperCase())
        .filter(Boolean);
    }

    function routeMatchesToken(routeCode, token) {
      const rc = String(routeCode || "").trim().toUpperCase();
      const tk = String(token || "").trim().toUpperCase();
      if (!rc || !tk) return false;
      if (rc === tk) return true;
      if (rc.startsWith(tk) && (rc.length === tk.length || !/\d/.test(rc[tk.length]))) {
        return true;
      }
      return false;
    }

    function parseSheetRuleRows(rows) {
      return (rows || []).map(r => ({
        routes: String(r.Routes ?? r.routes ?? "").trim(),
        act: String(r.Act ?? r.act ?? "").trim(),
        changedTo: splitTokens(r["Changed to"] ?? r.Changed_to ?? r.changedTo ?? "")
      })).filter(x => x.routes);
    }

    async function autoLoadExcelOnOpen() {
      const statusEl = document.getElementById("excelStatus");
      if (typeof XLSX === "undefined") {
        statusEl.textContent = "Using built-in dataset (XLSX library unavailable).";
        return;
      }
      const candidates = ["./Data Excel.xlsx", "Data Excel.xlsx", "./Data Excel_3.xlsx", "Data Excel_3.xlsx"];
      for (const file of candidates) {
        try {
          const resp = await fetch(encodeURI(file) + "?t=" + Date.now());
          if (!resp.ok) continue;
          const buf = await resp.arrayBuffer();
          const wb = XLSX.read(buf, { type: "array" });

          if (wb.Sheets["Route_stops"]) {
            const rawStops = XLSX.utils.sheet_to_json(wb.Sheets["Route_stops"], { defval: "" });
            if (rawStops.length) {
              stopsData = rawStops.map(r => ({
                route_code: String(r.route_code ?? "").trim(),
                stop_order: Number(r.stop_order ?? 0),
                stop_english_name: String(r.stop_english_name ?? "").trim(),
                stop_chinese_name: String(r.stop_chinese_name ?? "").trim(),
                boarding_fare: Number(r.boarding_fare ?? 0) || 0,
                offset: Number(r.travel_time_from_terminus ?? 0) || 0,
                condition: String(r.route_condition ?? "Normal").trim()
              })).filter(s => s.route_code);
            }
          }

          if (wb.Sheets["Timetable"]) {
            const rawTt = XLSX.utils.sheet_to_json(wb.Sheets["Timetable"], { defval: "" });
            if (rawTt.length) {
              timetableData = rawTt.map(r => ({
                route_code: String(r.route_code ?? "").trim(),
                departure_time: String(r.departure_time ?? "").trim(),
                interval: String(r.interval ?? "").trim()
              })).filter(t => t.route_code);
            }
          }

          const newRules = [];
          if (wb.Sheets["Z7_interchange_discount"]) {
            for (const r of XLSX.utils.sheet_to_json(wb.Sheets["Z7_interchange_discount"], { defval: "" })) {
              newRules.push({ zone: "z7", from: String(r.From_route ?? ""), to: String(r.To_route ?? ""), fee: Number(r.Fee ?? 0) });
            }
          }
          if (wb.Sheets["Northern_Interchange_discount"]) {
            for (const r of XLSX.utils.sheet_to_json(wb.Sheets["Northern_Interchange_discount"], { defval: "" })) {
              newRules.push({ zone: "northern", from: String(r.From_route ?? ""), to: String(r.To_route ?? ""), fee: Number(r.Fee ?? 0) });
            }
          }
          if (newRules.length) interchangeRules = newRules;

          for (const condName of conditionOptions) {
            if (wb.Sheets[condName]) {
              const parsed = parseSheetRuleRows(XLSX.utils.sheet_to_json(wb.Sheets[condName], { defval: "" }));
              if (parsed.length) conditionRules[condName] = parsed;
            }
          }

          statusEl.textContent = `Loaded: ${file.replace("./", "")} (${stopsData.length} stop rows)`;
          populateStops();
          renderRoutes();
          runNavi();
          return;
        } catch (err) {
          // Try next candidate
        }
      }
      statusEl.textContent = "Using built-in dataset (Excel file not found beside index.html).";
    }

    function formatRouteName(code) {
      let s = String(code || "").trim().toUpperCase();
      if (!s) return s;

      if (s.endsWith("M") && s.length >= 2) {
        let body = s.slice(0, -1).replace(/\d/, "2");
        while (body.length >= 2 && ["E", "W", "N", "S"].includes(body.slice(-1))) {
          body = body.slice(0, -1);
        }
        if (body.length >= 2 && body.slice(-1) === "A" && /\d/.test(body.slice(-2, -1))) {
          return body;
        }
        while (body.length >= 2 && ["A", "E", "W", "N", "S"].includes(body.slice(-1))) {
          body = body.slice(0, -1);
        }
        return body;
      }

      const last = s.slice(-1);
      if (/\d/.test(last) && s.length >= 2) {
        if (/\d/.test(s.slice(-2, -1))) return s;
        if (["A", "E", "W", "N", "S"].includes(s.slice(-2, -1))) return s.slice(0, -2);
      }
      if (["A", "E", "W", "N", "S"].includes(last) && s.length >= 2) {
        return s.slice(0, -1);
      }
      return s;
    }

    function parseDepTimes(depStr) {
      return String(depStr || "")
        .split(",")
        .map(s => s.trim())
        .filter(Boolean)
        .map(part => {
          const m = /^(\d{1,2}):(\d{2})(?::\d{2})?$/.exec(part);
          return m ? parseInt(m[1], 10) * 60 + parseInt(m[2], 10) : null;
        })
        .filter(v => v !== null);
    }

    function expandTimetableSlot(starts, intervalStr, nextStartMin) {
      if (!starts.length) return [];
      const iv = String(intervalStr || "").trim();
      if (!iv || ["-", "nan", "none"].includes(iv.toLowerCase())) {
        return [...starts];
      }

      if (iv.includes("+")) {
        const branches = iv.split("+").map(b => parseInt(b.trim(), 10)).filter(n => !Number.isNaN(n));
        const out = [];
        for (const sMin of starts) {
          for (const step of branches) {
            if (step > 0) {
              for (let c = sMin; c < nextStartMin; c += step) out.push(c);
            } else {
              out.push(sMin);
            }
          }
        }
        return out;
      }

      if (iv.includes(",")) {
        const steps = iv.split(",").map(x => parseInt(x.trim(), 10)).filter(n => !Number.isNaN(n) && n > 0);
        if (!steps.length) return [...starts];
        const out = [];
        for (const sMin of starts) {
          let curr = sMin;
          let idx = 0;
          out.push(curr);
          while (true) {
            const nxt = curr + steps[idx % steps.length];
            if (nxt >= nextStartMin) break;
            out.push(nxt);
            curr = nxt;
            idx += 1;
          }
        }
        return out;
      }

      const step = parseInt(iv, 10);
      if (Number.isNaN(step) || step <= 0) return [...starts];
      const out = [];
      for (const sMin of starts) {
        for (let c = sMin; c < nextStartMin; c += step) out.push(c);
      }
      return out;
    }

    function getRouteDepartures(routeCode, rows = timetableData) {
      const target = String(routeCode || "").trim().toUpperCase();
      const matched = rows.filter(r =>
        String(r.route_code || "").split(",").map(c => c.trim().toUpperCase()).includes(target)
      );
      const slots = matched
        .map(r => ({ starts: parseDepTimes(r.departure_time), iv: r.interval }))
        .filter(s => s.starts.length > 0)
        .sort((a, b) => a.starts[0] - b.starts[0]);

      const all = [];
      for (let i = 0; i < slots.length; i++) {
        const nextStart = i + 1 < slots.length ? slots[i + 1].starts[0] : 1439;
        all.push(...expandTimetableSlot(slots[i].starts, slots[i].iv, nextStart));
      }
      return [...new Set(all)].sort((a, b) => a - b);
    }

    function getCondButtonText() {
      const active = [...selectedConditions];
      if (!active.length) {
        return lang === "EN" ? "Condition ▾" : "特別狀況 ▾";
      }
      if (active.length <= 2) return `${active.join(", ")} ▾`;
      return `${active.length} selected ▾`;
    }

    function renderConditionMenus() {
      ["Routes", "Navi"].forEach(suffix => {
        document.getElementById("condBtn" + suffix).textContent = getCondButtonText();
        const menu = document.getElementById("condMenu" + suffix);
        menu.innerHTML = "";
        conditionOptions.forEach(opt => {
          const label = document.createElement("label");
          label.className = "chk-dd-option";
          const cb = document.createElement("input");
          cb.type = "checkbox";
          cb.checked = selectedConditions.has(opt);
          cb.onchange = () => onConditionCheckboxChange(opt, cb.checked);
          const span = document.createElement("span");
          span.textContent = opt;
          label.appendChild(cb);
          label.appendChild(span);
          menu.appendChild(label);
        });
      });
    }

    function onConditionCheckboxChange(opt, checked) {
      if (checked) selectedConditions.add(opt);
      else selectedConditions.delete(opt);
      renderConditionMenus();
      renderRoutes();
      runNavi();
    }

    function toggleCondMenu(target, event) {
      event.stopPropagation();
      const suffix = target === "routes" ? "Routes" : "Navi";
      const otherSuffix = target === "routes" ? "Navi" : "Routes";
      document.getElementById("condMenu" + otherSuffix).classList.remove("open");
      document.getElementById("condMenu" + suffix).classList.toggle("open");
    }

    function isNormalOrNightRoute(routeCode, cond) {
      const cLow = String(cond || "").trim().toLowerCase();
      return ["", "-", "nan", "none", "normal", "night", "regular"].includes(cLow);
    }

    function evaluateSingleCondition(routeCode, cond, condName) {
      const cLow = String(cond || "").trim().toLowerCase();
      const condTokens = cLow.split(/[,/+\n]/).map(t => t.trim()).filter(Boolean);
      const hasSpecialTag = condTokens.some(
        t => !["", "-", "nan", "none", "normal", "night", "regular", "deleted", "已取消"].includes(t)
      );
      const matchesThisCond = condTokens.some(t => t.includes(condName.toLowerCase()));

      const rules = conditionRules[condName] || [];
      let otherAct = null;
      let matchedAct = null;
      const allChangedTargets = [];

      for (const r of rules) {
        const act = String(r.act || "").toLowerCase();
        if (r.routes.trim().toLowerCase() === "other routes") {
          otherAct = act;
          continue;
        }
        (r.changedTo || []).forEach(t => allChangedTargets.push(t.toUpperCase()));
        for (const tok of splitTokens(r.routes)) {
          if (routeMatchesToken(routeCode, tok)) {
            matchedAct = act;
          }
        }
      }

      if (matchedAct === "cancel" || matchedAct === "change") {
        return false;
      }

      if (allChangedTargets.some(tgt => routeMatchesToken(routeCode, tgt))) {
        return matchesThisCond || (otherAct !== "cancel" && isNormalOrNightRoute(routeCode, cond));
      }

      if (otherAct === "cancel") {
        return false;
      }

      return hasSpecialTag ? matchesThisCond : isNormalOrNightRoute(routeCode, cond);
    }
    
    function matchesCondition(routeCode, cond) {
      if (!selectedConditions.size) {
        return isNormalOrNightRoute(routeCode, cond);
      }
      return [...selectedConditions].some(condName =>
        evaluateSingleCondition(routeCode, cond, condName)
      );
    }

    function stopName(row) {
      return lang === "ZH" ? (row.stop_chinese_name || row.stop_english_name) : (row.stop_english_name || row.stop_chinese_name);
    }

    function isDeleted(cond) {
      const s = String(cond || "").toLowerCase();
      return s.includes("deleted") || s.includes("已取消");
    }

    function isInterchangeStop(stopLabel, zone) {
      const s = String(stopLabel || "").toLowerCase();
      if (zone === "z7") return s.includes("z7") || s.includes("western harbour") || s.includes("西區海底隧道");
      if (zone === "northern") return s.includes("northern") || s.includes("北環");
      return false;
    }

    function getInterchangeFee(rFrom, rTo, transferStop) {
      for (const rule of interchangeRules) {
        if (!isInterchangeStop(transferStop, rule.zone)) continue;
        if (String(rFrom).toUpperCase().startsWith(rule.from.toUpperCase()) &&
            String(rTo).toUpperCase().startsWith(rule.to.toUpperCase())) {
          return rule.fee;
        }
      }
      return null;
    }

    function parseHHMM(val) {
      const m = /^(\d{1,2}):(\d{2})$/.exec((val || "").trim());
      if (!m) return 8 * 60;
      return parseInt(m[1], 10) * 60 + parseInt(m[2], 10);
    }

    function fmtMin(mins) {
      const total = ((Math.round(mins) % 1440) + 1440) % 1440;
      return `${String(Math.floor(total / 60)).padStart(2, "0")}:${String(total % 60).padStart(2, "0")}`;
    }

    function toggleLang() {
      lang = lang === "EN" ? "ZH" : "EN";
      document.getElementById("langBtn").textContent = lang === "EN" ? "ZH" : "EN";
      document.getElementById("appTitle").textContent = lang === "EN" ? "Sunshine Islands Bus App" : "陽光群島巴士應用程式";
      document.getElementById("tabRoutesBtn").textContent = lang === "EN" ? "🚌 Routes" : "🚌 路線";
      document.getElementById("tabNaviBtn").textContent = lang === "EN" ? "🧭 Navi" : "🧭 導航";
      document.getElementById("tabMapBtn").textContent = lang === "EN" ? "🗺️ Map" : "🗺️ 地圖";
      document.getElementById("lblDeleted1").textContent = lang === "EN" ? "Show Deleted Routes" : "顯示已取消路線";
      document.getElementById("lblDeleted2").textContent = lang === "EN" ? "Show Deleted Routes" : "顯示已取消路線";
      document.getElementById("lblOrigin").textContent = lang === "EN" ? "Origin Stop" : "起點站";
      document.getElementById("lblDest").textContent = lang === "EN" ? "Destination Stop (type first syllable)" : "終點站（輸入開頭字節／拼音）";
      renderConditionMenus();
      populateStops();
      renderRoutes();
      runNavi();
    }

    function showPage(name) {
      ["routes", "navi", "map"].forEach(p => {
        document.getElementById("page-" + p).classList.toggle("active", p === name);
      });
      document.getElementById("tabRoutesBtn").classList.toggle("active", name === "routes");
      document.getElementById("tabNaviBtn").classList.toggle("active", name === "navi");
      document.getElementById("tabMapBtn").classList.toggle("active", name === "map");
    }

    function renderRoutes() {
      const q = document.getElementById("routeSearch").value.trim().toLowerCase();
      const showDel = document.getElementById("chkDeletedRoutes").checked;

      const byRoute = {};
      for (const row of stopsData) {
        const key = `${row.route_code}||${row.condition || "Normal"}`;
        byRoute[key] = byRoute[key] || [];
        byRoute[key].push(row);
      }

      const container = document.getElementById("routesList");
      container.innerHTML = "";

      for (const [, rows] of Object.entries(byRoute)) {
        rows.sort((a, b) => a.stop_order - b.stop_order);
        const code = rows[0].route_code;
        const cond = rows[0].condition || "Normal";
        if (!showDel && isDeleted(cond)) continue;
        if (!matchesCondition(code, cond)) continue;

        const dispCode = formatRouteName(code);
        const first = stopName(rows[0]);
        const last = stopName(rows[rows.length - 1]);
        const textBlob = `${code} ${dispCode} ${cond} ${first} ${last} ${rows.map(stopName).join(" ")}`.toLowerCase();
        if (q && !textBlob.includes(q)) continue;

        const card = document.createElement("div");
        card.className = "card";
        card.innerHTML = `<strong>${dispCode}</strong><span class="badge">${cond || "Normal"}</span><div style="margin-top:4px;font-size:13px;">${first} ➔ ${last}</div>` +
          rows.map(r => `<div class="stop-line"><span>${r.stop_order}. ${stopName(r)}</span><span>$${Number(r.boarding_fare).toFixed(1)}</span></div>`).join("");
        container.appendChild(card);
      }
    }

    function getAllStopNames() {
      return [...new Set(stopsData.map(stopName).filter(Boolean))].sort();
    }

    function populateStops() {
      const names = getAllStopNames();
      const sel = document.getElementById("naviOrigin");
      sel.innerHTML = names.map(n => `<option value="${n}">${n}</option>`).join("");
      renderDestDropdown(document.getElementById("naviDestInput").value);
    }

    function renderDestDropdown(typedVal) {
      const prefix = (typedVal || "").trim().toLowerCase();
      const all = getAllStopNames();
      const matches = prefix ? all.filter(n => n.toLowerCase().startsWith(prefix)) : all;
      const dd = document.getElementById("destDropdown");
      dd.innerHTML = "";
      for (const name of matches) {
        const div = document.createElement("div");
        div.className = "dropdown-item";
        div.textContent = name;
        div.onclick = () => {
          document.getElementById("naviDestInput").value = name;
          dd.style.display = "none";
        };
        dd.appendChild(div);
      }
      dd.style.display = matches.length ? "block" : "none";
    }

    function onDestInput() { renderDestDropdown(document.getElementById("naviDestInput").value); }
    function onDestFocus() { renderDestDropdown(document.getElementById("naviDestInput").value); }

    document.addEventListener("click", (e) => {
      if (!e.target.closest("#naviDestInput") && !e.target.closest("#destDropdown")) {
        document.getElementById("destDropdown").style.display = "none";
      }
      if (!e.target.closest(".chk-dd")) {
        document.querySelectorAll(".chk-dd-menu").forEach(m => m.classList.remove("open"));
      }
    });

    function getNextArrival(code, offset, earliestMin) {
      const deps = getRouteDepartures(code);
      if (!deps.length) return earliestMin;
      for (const d of deps) {
        const arr = d + (offset || 0);
        if (arr >= earliestMin) return arr;
      }
      return null;
    }

    function runNavi() {
      const origin = document.getElementById("naviOrigin").value.trim();
      const dest = document.getElementById("naviDestInput").value.trim();
      const startMin = parseHHMM(document.getElementById("naviDep").value);
      const showDel = document.getElementById("chkDeletedNavi").checked;
      const sortMode = document.getElementById("naviSort").value;

      const byRoute = {};
      for (const r of stopsData) {
        if (!showDel && isDeleted(r.condition)) continue;
        if (!matchesCondition(r.route_code, r.condition)) continue;
        byRoute[r.route_code] = byRoute[r.route_code] || [];
        byRoute[r.route_code].push(r);
      }

      const results = [];

      for (const [code, rows] of Object.entries(byRoute)) {
        rows.sort((a, b) => a.stop_order - b.stop_order);
        const o = rows.find(x => stopName(x) === origin);
        const d = rows.find(x => stopName(x) === dest);
        if (o && d && o.stop_order < d.stop_order) {
          const boardArr = getNextArrival(code, o.offset || 0, startMin);
          if (boardArr === null) continue;
          const ride = Math.max(0, (d.offset || 0) - (o.offset || 0));
          const fare = Number(o.boarding_fare || 0);
          results.push({
            type: "Direct",
            dep: boardArr,
            arr: boardArr + ride,
            totalMins: (boardArr + ride) - startMin,
            totalFare: fare,
            summary: `${formatRouteName(code)}: ${origin} ➔ ${dest} ($${fare.toFixed(1)})`
          });
        }
      }

      for (const [r1, rows1] of Object.entries(byRoute)) {
        rows1.sort((a, b) => a.stop_order - b.stop_order);
        const o = rows1.find(x => stopName(x) === origin);
        if (!o) continue;
        for (const mid1 of rows1.filter(x => x.stop_order > o.stop_order)) {
          const midName = stopName(mid1);
          if (midName === dest) continue;
          const leg1Board = getNextArrival(r1, o.offset || 0, startMin);
          if (leg1Board === null) continue;
          const m1 = Math.max(0, (mid1.offset || 0) - (o.offset || 0));
          const arr1 = leg1Board + m1;

          for (const [r2, rows2] of Object.entries(byRoute)) {
            if (r1 === r2) continue;
            rows2.sort((a, b) => a.stop_order - b.stop_order);
            const mid2 = rows2.find(x => stopName(x) === midName);
            const d = rows2.find(x => stopName(x) === dest);
            if (mid2 && d && mid2.stop_order < d.stop_order) {
              const leg2Board = getNextArrival(r2, mid2.offset || 0, arr1 + 3);
              if (leg2Board === null) continue;
              const m2 = Math.max(0, (d.offset || 0) - (mid2.offset || 0));
              const arr2 = leg2Board + m2;
              const f1 = Number(o.boarding_fare || 0);
              const f2 = Number(mid2.boarding_fare || 0);
              const disc = getInterchangeFee(r1, r2, midName);
              const leg2Fare = disc !== null ? Math.max(0, disc) : f2;
              results.push({
                type: "1 Transfer",
                dep: leg1Board,
                arr: arr2,
                totalMins: arr2 - startMin,
                totalFare: f1 + leg2Fare,
                summary: `${formatRouteName(r1)} (${origin} ➔ ${midName}, $${f1.toFixed(1)}) + ${formatRouteName(r2)} (${midName} ➔ ${dest}, $${leg2Fare.toFixed(1)})`
              });
            }
          }
        }
      }

      results.sort((a, b) => sortMode === "fare" ? (a.totalFare - b.totalFare || a.totalMins - b.totalMins) : (a.totalMins - b.totalMins || a.totalFare - b.totalFare));

      const out = document.getElementById("naviResults");
      out.innerHTML = results.length
        ? results.map((item, idx) => `<div class="card"><strong>#${idx + 1} ${item.type} (${fmtMin(item.dep)} ➔ ${fmtMin(item.arr)})</strong> — ${item.totalMins}m | $${item.totalFare.toFixed(1)}<div style="font-size:12px;margin-top:4px;">${item.summary}</div></div>`).join("")
        : `<div class="card">No travelling ways found between these two stops for this time.</div>`;
    }

    function updateMapZoom() {
      const pct = document.getElementById("mapZoom").value;
      document.getElementById("mapImg").style.width = pct + "%";
    }

    setInterval(() => {
      document.getElementById("clock").textContent = new Date().toTimeString().slice(0, 8);
    }, 1000);
    document.getElementById("clock").textContent = new Date().toTimeString().slice(0, 8);

    renderConditionMenus();
    populateStops();
    renderRoutes();
    autoLoadExcelOnOpen();
  </script>
</body>
</html>