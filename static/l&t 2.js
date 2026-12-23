document.addEventListener("DOMContentLoaded", () => {
  const hazardFilter = document.getElementById("hazardFilter");
  const form = document.getElementById("sprinklerForm");
  const autofillBtn = document.getElementById("autofillBtn");
  const calculateBtn = document.getElementById("calculateBtn");
  const processingBanner = document.getElementById("processingBanner");
  const resultSection = document.getElementById("resultSection");
  const resultTableBody = document.getElementById("resultTableBody");

  const AUTOFILL_DATA = {
    light: {
      occupancy: "Offices",
      area: "23",
      coverage: "34",
      app_rate: "2.25",
      k_factor: "80",
      min_pressure: "67.0",
      duration: "90.0",
    },
    ordinary: {
      occupancy: "Commercial Shops",
      area: "40",
      coverage: "30",
      app_rate: "2.0",
      k_factor: "160",
      min_pressure: "89.0",
      duration: "69.0",
    },
    high: {
      occupancy: "High-Piled Storage",
      area: "9",
      coverage: "7",
      app_rate: "12.2",
      k_factor: "160",
      min_pressure: "90.0",
      duration: "90.0",
    },
  };

  function getSelectedHazard() {
    const val = hazardFilter ? hazardFilter.value : "all";
    return ["light", "ordinary", "high"].includes(val) ? val : "all";
  }

  function applyHazardLockState() {
    if (!hazardFilter || !form) return;
    const selected = getSelectedHazard();

    document.querySelectorAll("thead th[data-hazard]").forEach((th) => {
      const allowed = selected === "all" || th.getAttribute("data-hazard") === selected;
      th.classList.toggle("hazard-disabled-header", !allowed);
    });

    document.querySelectorAll("tbody td[data-hazard]").forEach((cell) => {
      const colHazard = cell.getAttribute("data-hazard");
      const allowed = selected === "all" || colHazard === selected;
      const controls = cell.querySelectorAll("input, select");
      let shield = cell.querySelector(".hazard-block-shield");

      cell.classList.toggle("hazard-disabled-cell", !allowed);

      if (!allowed) {
        if (!shield) {
          shield = document.createElement("div");
          shield.className = "hazard-block-shield";
          shield.title = "Blocked: select this hazard from the dropdown to edit";
          cell.appendChild(shield);
        }
        controls.forEach((el) => {
          if (el.tagName === "INPUT" && el.type === "number") el.value = "0";
          else if (el.name && el.name.endsWith("_k_factor")) el.value = "80";
          else if (el.tagName === "SELECT") el.selectedIndex = 0;
          el.disabled = true;
        });
      } else {
        if (shield) shield.remove();
        controls.forEach((el) => {
          el.disabled = false;
        });
      }
    });
  }

  if (hazardFilter) {
    hazardFilter.addEventListener("change", applyHazardLockState);
    applyHazardLockState();
  }

  if (autofillBtn && form) {
    autofillBtn.addEventListener("click", () => {
      const selected = getSelectedHazard();
      if (selected === "all") {
        alert("First Select Hazard dropdown-la Light, Ordinary, or High select pannunga.");
        return;
      }

      applyHazardLockState();

      const preset = AUTOFILL_DATA[selected];
      if (!preset) return;

      Object.entries(preset).forEach(([field, val]) => {
        const el = form.querySelector(`[name="${selected}_${field}"]`);
        if (el) {
          el.disabled = false;
          el.value = String(val);
          el.dispatchEvent(new Event("change", { bubbles: true }));
        }
      });
    });
  }

  if (form) {
    form.addEventListener("submit", async (e) => {
      e.preventDefault();

      const selectedHazard = getSelectedHazard();
      const effectiveHazard = selectedHazard === "all" ? "light" : selectedHazard;

      const disabledEls = Array.from(form.querySelectorAll(":disabled"));
      disabledEls.forEach((el) => (el.disabled = false));
      const payload = Object.fromEntries(new FormData(form).entries());
      applyHazardLockState();

      payload.selected_hazard = effectiveHazard;

      if (calculateBtn) calculateBtn.disabled = true;
      if (autofillBtn) autofillBtn.disabled = true;
      if (processingBanner) processingBanner.classList.remove("hidden");
      if (resultSection) resultSection.classList.add("hidden");

      try {
        const res = await fetch("/calculate", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(payload),
        });
        if (!res.ok) throw new Error(`Server error (${res.status})`);
        const data = await res.json();
        renderResultTable(data, effectiveHazard);
        if (data.excel_error) alert(`Excel note: ${data.excel_error}`);
      } catch (err) {
        alert(`Calculation failed: ${err.message}`);
      } finally {
        if (processingBanner) processingBanner.classList.add("hidden");
        if (calculateBtn) calculateBtn.disabled = false;
        if (autofillBtn) autofillBtn.disabled = false;
      }
    });
  }

  function renderResultTable(data, fallbackHazard = "light") {
    const selected = ["light", "ordinary", "high"].includes(data.selected_hazard)
      ? data.selected_hazard
      : fallbackHazard;

    const r = data.results || {};
    const hData = r[selected] || {};
    const resultHazardHeading = document.getElementById("resultHazardHeading");
    const resultTableHead =
      document.getElementById("resultTableHead") ||
      document.querySelector(".result-table thead tr");
    const resultNoteCell = document.getElementById("resultNoteCell");

    const labelMap = {
      light: "LIGHT HAZARD",
      ordinary: "ORDINARY HAZARD",
      high: "HIGH HAZARD",
    };

    const heading = labelMap[selected] || "LIGHT HAZARD";
    if (resultHazardHeading) resultHazardHeading.textContent = `${heading} RESULT`;
    if (resultTableHead) {
      resultTableHead.innerHTML = `
        <th class="col-param">PARAMETER</th>
        <th class="col-unit">UNIT</th>
        <th class="col-hazard">${heading}</th>
      `;
    }
    if (resultNoteCell) resultNoteCell.setAttribute("colspan", "3");

    const rowsDef = [
      ["Type of Occupancy", "-", hData.occupancy ?? "-"],
      ["Assumed maximum area of operation", "m²", hData.area ?? 0],
      ["Coverage per sprinkler", "m²", hData.coverage ?? 0],
      ["Application rate", "lpm/m²", hData.app_rate ?? 0],
      ["Selected K-Factor", "lpm/√bar", hData.k ?? 0],
      ["Minimum pressure at sprinkler", "kg/cm²", hData.pressure ?? 0],
      ["Duration of pump operation", "Hours", hData.duration ?? 0],
      ["Minimum Flow Rate", "LPM", hData.flow ?? 0],
      ["Total number of Sprinkler as per the Calculation", "No", hData.sprinklers ?? 0],
      ["Actual Discharge per Sprinkler", "LPM", hData.actual_discharge ?? 0],
      ["Theoretical Discharge per Sprinkler", "LPM", hData.theoretical_discharge ?? 0],
      ["Total Theoretical flow for Sprinkler system", "LPM", hData.theoretical_total ?? 0],
      ["Total actual flow for Sprinkler system", "LPM", hData.actual_total ?? 0],
      ["Theoretical flow for Sprinkler system (Total)", "m³/hr", hData.theoretical_m3hr ?? 0],
      ["Actual flow for Sprinkler system (Total)", "m³/hr", hData.actual_m3hr ?? 0],
      ["Fire Water Storage Tank Capacity", "KL", hData.tank_capacity ?? 0],
      ["Water Demand for Sprinkler System", "KL", hData.water_demand ?? 0],
    ];

    resultTableBody.innerHTML = rowsDef
      .map(
        ([param, unit, val]) => `
        <tr>
          <td class="label-cell">${param}</td>
          <td class="unit-cell">${unit}</td>
          <td class="result-value-cell">${val}</td>
        </tr>`
      )
      .join("");

    resultSection.classList.remove("hidden");
    resultSection.scrollIntoView({ behavior: "smooth" });
  }
});