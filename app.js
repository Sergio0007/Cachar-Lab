const summary = {
  workbook: "Cachar Lab Rev..xlsx",
  totalHospitals: 11,
  totalGross: 628664.98,
  totalTargetPerEmployee: 1080000,
  totalTarget: 3555000,
  totalRequiredUplift: 3001335.02,
  totalRegularEmployees: 19,
  totalStipendEmployees: 5
};

const hospitalRows = [
  {
    hospital: "S.M.DEB CIVIL HOSPITAL SILCHAR",
    category: "DH",
    empType: "Regular",
    gross: 133082.48,
    reg: 4,
    stipend: 0,
    revenueRegular: 33270.62,
    revenueStipend: 0,
    target: 75000,
    gap: -266729.38,
    requiredUplift: 166917.52,
    requiredPercentage: 125.42
  },
  {
    hospital: "S.K.ROY CIVIL HOSPITAL",
    category: "DH",
    empType: "Regular",
    gross: 124218.84,
    reg: 5,
    stipend: 0,
    revenueRegular: 24843.77,
    revenueStipend: 0,
    target: 75000,
    gap: -350156.23,
    requiredUplift: 250781.16,
    requiredPercentage: 201.89
  },
  {
    hospital: "KARIMGANJ CIVIL HOSPITAL",
    category: "DH",
    empType: "Stipend",
    gross: 115084.79,
    reg: 3,
    stipend: 1,
    revenueRegular: 38361.6,
    revenueStipend: 115084.79,
    target: 75000,
    gap: -146553.61,
    requiredUplift: 184915.21,
    requiredPercentage: 160.68
  },
  {
    hospital: "HAFLONG CIVIL HOSPITAL",
    category: "DH",
    empType: "Regular",
    gross: 104652.11,
    reg: 4,
    stipend: 0,
    revenueRegular: 26163.03,
    revenueStipend: 0,
    target: 600000,
    gap: -2373836.97,
    requiredUplift: 2295347.89,
    requiredPercentage: 2193.31
  },
  {
    hospital: "MOHANPUR CHC",
    category: "CHC",
    empType: "Regular",
    gross: 27394.1,
    reg: 1,
    stipend: 0,
    revenueRegular: 27394.1,
    revenueStipend: 0,
    target: 45000,
    gap: -17605.9,
    requiredUplift: 17605.9,
    requiredPercentage: 64.27
  },
  {
    hospital: "ALGAPUR MODEL HOSPITAL",
    category: "CHC",
    empType: "Stipend",
    gross: 26438.26,
    reg: 0,
    stipend: 1,
    revenueRegular: 0,
    revenueStipend: 26438.26,
    target: 30000,
    gap: -3561.74,
    requiredUplift: 3561.74,
    requiredPercentage: 13.47
  },
  {
    hospital: "SRIGOURI CHC",
    category: "CHC",
    empType: "Stipend",
    gross: 23537.66,
    reg: 0,
    stipend: 1,
    revenueRegular: 0,
    revenueStipend: 23537.66,
    target: 30000,
    gap: -6462.34,
    requiredUplift: 6462.34,
    requiredPercentage: 27.46
  },
  {
    hospital: "MG MODEL HOSPITAL CHOTO DUDHPATIL",
    category: "CHC",
    empType: "Regular",
    gross: 23436.64,
    reg: 1,
    stipend: 0,
    revenueRegular: 23436.64,
    revenueStipend: 0,
    target: 45000,
    gap: -21563.36,
    requiredUplift: 21563.36,
    requiredPercentage: 92.01
  },
  {
    hospital: "PATHERKANDI CHC",
    category: "CHC",
    empType: "Stipend",
    gross: 22527.46,
    reg: 0,
    stipend: 1,
    revenueRegular: 0,
    revenueStipend: 22527.46,
    target: 30000,
    gap: -7472.54,
    requiredUplift: 7472.54,
    requiredPercentage: 33.17
  },
  {
    hospital: "LALA CHC",
    category: "CHC",
    empType: "Stipend",
    gross: 15051.98,
    reg: 0,
    stipend: 1,
    revenueRegular: 0,
    revenueStipend: 15051.98,
    target: 30000,
    gap: -14948.02,
    requiredUplift: 14948.02,
    requiredPercentage: 99.31
  },
  {
    hospital: "KACHUADAM MG MODEL HOSPITAL",
    category: "CHC",
    empType: "Regular",
    gross: 13240.66,
    reg: 1,
    stipend: 0,
    revenueRegular: 13240.66,
    revenueStipend: 0,
    target: 45000,
    gap: -31759.34,
    requiredUplift: 31759.34,
    requiredPercentage: 239.86
  }
];

const categoryBreakdown = [
  { key: "CHC", gross: 151626.76, regularEmployees: 3, stipendEmployees: 4, requiredUplift: 103373.24, hospitals: 7 },
  { key: "DH", gross: 477038.22, regularEmployees: 16, stipendEmployees: 1, requiredUplift: 2897961.78, hospitals: 4 }
];

const employeeTypeBreakdown = [
  { key: "Regular", gross: 426024.83, target: 885000, requiredUplift: 2783975.17, hospitals: 6 },
  { key: "Stipend", gross: 202640.15, target: 195000, requiredUplift: 217359.85, hospitals: 5 }
];

const mixData = [
  {
    title: "Employee type",
    items: [
      { label: "Regular", gross: 426024.83, sublabel: "6 hospitals | 19 employees" },
      { label: "Stipend", gross: 202640.15, sublabel: "5 hospitals | 5 employees" }
    ]
  },
  {
    title: "Category gross",
    items: [
      { label: "DH", gross: 477038.22, sublabel: "4 hospitals" },
      { label: "CHC", gross: 151626.76, sublabel: "7 hospitals" }
    ]
  },
  {
    title: "Uplift load",
    items: [
      { label: "DH", gross: 2897961.78, sublabel: "Required uplift" },
      { label: "CHC", gross: 103373.24, sublabel: "Required uplift" }
    ]
  }
];

const kpiGrid = document.querySelector("#kpiGrid");
const hospitalChart = document.querySelector("#hospitalChart");
const districtChart = document.querySelector("#districtChart");
const dateChart = document.querySelector("#dateChart");
const mixGrid = document.querySelector("#mixGrid");
const tableBody = document.querySelector("#tableBody");
const totalRow = document.querySelector("#totalRow");
const detailModal = document.querySelector("#detailModal");
const modalClose = document.querySelector("#modalClose");
const modalEyebrow = document.querySelector("#modalEyebrow");
const modalTitle = document.querySelector("#modalTitle");
const modalSubtitle = document.querySelector("#modalSubtitle");
const modalMetrics = document.querySelector("#modalMetrics");

const formatCurrency = (value) =>
  new Intl.NumberFormat("en-IN", {
    style: "currency",
    currency: "INR",
    maximumFractionDigits: 0
  }).format(value);

const formatCompactCurrency = (value) =>
  new Intl.NumberFormat("en-IN", {
    style: "currency",
    currency: "INR",
    notation: "compact",
    maximumFractionDigits: 1
  }).format(value);

const formatNumber = (value, digits = 0) =>
  new Intl.NumberFormat("en-IN", {
    minimumFractionDigits: digits,
    maximumFractionDigits: digits
  }).format(value);

const formatPercent = (value) =>
  `${new Intl.NumberFormat("en-IN", {
    maximumFractionDigits: 2
  }).format(value)}%`;

const sumBy = (items, key) => items.reduce((total, item) => total + item[key], 0);
const employeeCount = (item) => item.reg + item.stipend;
const totalTargetForRow = (item) => item.target * employeeCount(item);

function renderKpis() {
  const achievement = (summary.totalGross / summary.totalTarget) * 100;
  const avgGrossPerHospital = summary.totalGross / summary.totalHospitals;

  const kpis = [
    {
      label: "Total Gross Revenue",
      value: formatCompactCurrency(summary.totalGross),
      subtext: `${formatCurrency(summary.totalGross)} across all hospitals`
    },
    {
      label: "Total Target",
      value: formatCompactCurrency(summary.totalTarget),
      subtext: `${formatPercent(achievement)} of employee-adjusted target achieved`
    },
    {
      label: "Required Uplift",
      value: formatCompactCurrency(summary.totalRequiredUplift),
      subtext: `${formatCurrency(summary.totalRequiredUplift)} still needed`
    },
    {
      label: "Hospital Count",
      value: formatNumber(summary.totalHospitals),
      subtext: `${formatNumber(summary.totalRegularEmployees)} regular and ${formatNumber(summary.totalStipendEmployees)} stipend employees`
    },
    {
      label: "Avg. Gross / Hospital",
      value: formatCompactCurrency(avgGrossPerHospital),
      subtext: `${summary.workbook} is the current source`
    }
  ];

  kpiGrid.innerHTML = kpis
    .map(
      (kpi) => `
        <article class="kpi-card">
          <p class="kpi-label">${kpi.label}</p>
          <p class="kpi-value">${kpi.value}</p>
          <p class="kpi-subtext">${kpi.subtext}</p>
        </article>
      `
    )
    .join("");
}

function renderHospitalChart() {
  const maxGross = Math.max(...hospitalRows.map((item) => item.gross));
  const maxUplift = Math.max(...hospitalRows.map((item) => item.requiredUplift));

  hospitalChart.innerHTML = hospitalRows
    .slice()
    .sort((a, b) => b.gross - a.gross)
    .map((item) => {
      const revenueWidth = (item.gross / maxGross) * 100;
      const upliftWidth = (item.requiredUplift / maxUplift) * 100;
      return `
        <div class="bar-row" role="button" tabindex="0" data-type="hospital" data-key="${item.hospital}">
          <div class="bar-meta">
            <span>${item.hospital}</span>
            <span>${item.category} | ${item.empType}</span>
          </div>
          <div class="bar-track">
            <span class="bar-fill" style="width:${revenueWidth}%"></span>
            <span class="bar-fill-secondary" style="width:${upliftWidth}%"></span>
          </div>
          <div class="bar-values">
            <span>Gross: ${formatCurrency(item.gross)}</span>
            <span>Uplift: ${formatCurrency(item.requiredUplift)}</span>
          </div>
        </div>
      `;
    })
    .join("");
}

function renderCategoryChart() {
  const maxGross = Math.max(...categoryBreakdown.map((item) => item.gross));

  districtChart.innerHTML = categoryBreakdown
    .map((item) => {
      const width = (item.gross / maxGross) * 100;
      return `
        <div class="gap-row" role="button" tabindex="0" data-type="category" data-key="${item.key}">
          <div class="gap-meta">
            <span>${item.key}</span>
            <span>${formatCurrency(item.gross)}</span>
          </div>
          <div class="gap-pill">
            <span style="width:${width}%"></span>
          </div>
        </div>
      `;
    })
    .join("");
}

function renderUpliftChart() {
  const maxUplift = Math.max(...hospitalRows.map((item) => item.requiredUplift));

  dateChart.innerHTML = hospitalRows
    .slice()
    .sort((a, b) => b.requiredUplift - a.requiredUplift)
    .map((item) => {
      const width = (item.requiredUplift / maxUplift) * 100;
      return `
        <div class="bar-row" role="button" tabindex="0" data-type="hospital" data-key="${item.hospital}">
          <div class="bar-meta">
            <span>${item.hospital}</span>
            <span>${formatPercent(item.requiredPercentage)}</span>
          </div>
          <div class="bar-track">
            <span class="bar-fill" style="width:${width}%"></span>
          </div>
          <div class="bar-values">
            <span>Required uplift: ${formatCurrency(item.requiredUplift)}</span>
            <span>Total target: ${formatCurrency(totalTargetForRow(item))}</span>
          </div>
        </div>
      `;
    })
    .join("");
}

function renderMixGrid() {
  mixGrid.innerHTML = mixData
    .map((block) => {
      const maxGross = Math.max(...block.items.map((item) => item.gross));
      return `
        <article class="mix-block">
          <h3>${block.title}</h3>
          <div class="mix-list">
            ${block.items
              .map((item) => {
                const width = (item.gross / maxGross) * 100;
                return `
                  <div class="mix-item">
                    <div class="mix-line">
                      <span>${item.label}</span>
                      <span class="mix-meta">${formatCurrency(item.gross)} | ${item.sublabel}</span>
                    </div>
                    <div class="mix-pill">
                      <span style="width:${width}%"></span>
                    </div>
                  </div>
                `;
              })
              .join("")}
          </div>
        </article>
      `;
    })
    .join("");
}

function renderTable() {
  tableBody.innerHTML = hospitalRows
    .slice()
    .sort((a, b) => b.gross - a.gross)
    .map(
      (item) => `
        <tr>
          <td>${item.hospital}</td>
          <td>${item.category}</td>
          <td>${item.empType}</td>
          <td>${formatCurrency(item.gross)}</td>
          <td>${formatNumber(item.reg)}</td>
          <td>${formatNumber(item.stipend)}</td>
          <td>${formatCurrency(totalTargetForRow(item))}</td>
          <td class="negative">${formatCurrency(item.requiredUplift)}</td>
          <td>${formatPercent(item.requiredPercentage)}</td>
        </tr>
      `
    )
    .join("");

  totalRow.innerHTML = `
    <td>Total</td>
    <td>2 categories</td>
    <td>Mixed</td>
    <td>${formatCurrency(summary.totalGross)}</td>
    <td>${formatNumber(summary.totalRegularEmployees)}</td>
    <td>${formatNumber(summary.totalStipendEmployees)}</td>
    <td>${formatCurrency(summary.totalTarget)}</td>
    <td class="negative">${formatCurrency(summary.totalRequiredUplift)}</td>
    <td>${formatPercent((summary.totalRequiredUplift / summary.totalGross) * 100)}</td>
  `;
}

function openModal(detail) {
  modalEyebrow.textContent = detail.eyebrow;
  modalTitle.textContent = detail.title;
  modalSubtitle.textContent = detail.subtitle;
  modalMetrics.innerHTML = detail.metrics
    .map(
      (metric) => `
        <div class="modal-metric">
          <p class="metric-label">${metric.label}</p>
          <p class="metric-value">${metric.value}</p>
        </div>
      `
    )
    .join("");
  detailModal.classList.remove("hidden");
  detailModal.setAttribute("aria-hidden", "false");
}

function closeModal() {
  detailModal.classList.add("hidden");
  detailModal.setAttribute("aria-hidden", "true");
}

function getDetailPayload(type, key) {
  if (type === "hospital") {
    const item = hospitalRows.find((entry) => entry.hospital === key);
    if (!item) return null;
    const totalEmployees = item.reg + item.stipend;
    return {
      eyebrow: "Hospital detail",
      title: item.hospital,
      subtitle: `${item.category} | ${item.empType} focus hospital`,
      metrics: [
        { label: "Gross revenue", value: formatCurrency(item.gross) },
        { label: "Target / employee", value: formatCurrency(item.target) },
        { label: "Total target", value: formatCurrency(totalTargetForRow(item)) },
        { label: "Required uplift", value: formatCurrency(item.requiredUplift) },
        { label: "Required %", value: formatPercent(item.requiredPercentage) },
        { label: "Employees", value: formatNumber(totalEmployees) },
        { label: "Gross / employee", value: formatCurrency(item.gross / Math.max(totalEmployees, 1)) }
      ]
    };
  }

  if (type === "category") {
    const item = categoryBreakdown.find((entry) => entry.key === key);
    if (!item) return null;
    return {
      eyebrow: "Category detail",
      title: item.key,
      subtitle: "Revenue and uplift grouped by hospital category",
      metrics: [
        { label: "Gross revenue", value: formatCurrency(item.gross) },
        { label: "Required uplift", value: formatCurrency(item.requiredUplift) },
        { label: "Hospitals", value: formatNumber(item.hospitals) },
        { label: "Regular employees", value: formatNumber(item.regularEmployees) },
        { label: "Stipend employees", value: formatNumber(item.stipendEmployees) },
        { label: "Gross share", value: formatPercent((item.gross / summary.totalGross) * 100) }
      ]
    };
  }

  return null;
}

function handleInteractiveSelection(event) {
  const trigger = event.target.closest("[data-type][data-key]");
  if (!trigger) {
    return;
  }
  const detail = getDetailPayload(trigger.dataset.type, trigger.dataset.key);
  if (detail) {
    openModal(detail);
  }
}

function handleInteractiveKeydown(event) {
  if (event.key !== "Enter" && event.key !== " ") {
    return;
  }
  const trigger = event.target.closest("[data-type][data-key]");
  if (!trigger) {
    return;
  }
  event.preventDefault();
  const detail = getDetailPayload(trigger.dataset.type, trigger.dataset.key);
  if (detail) {
    openModal(detail);
  }
}

function renderDashboard() {
  renderKpis();
  renderHospitalChart();
  renderCategoryChart();
  renderUpliftChart();
  renderMixGrid();
  renderTable();
}

renderDashboard();
hospitalChart.addEventListener("click", handleInteractiveSelection);
districtChart.addEventListener("click", handleInteractiveSelection);
dateChart.addEventListener("click", handleInteractiveSelection);
hospitalChart.addEventListener("keydown", handleInteractiveKeydown);
districtChart.addEventListener("keydown", handleInteractiveKeydown);
dateChart.addEventListener("keydown", handleInteractiveKeydown);
modalClose.addEventListener("click", closeModal);
detailModal.addEventListener("click", (event) => {
  if (event.target === detailModal) {
    closeModal();
  }
});
document.addEventListener("keydown", (event) => {
  if (event.key === "Escape" && !detailModal.classList.contains("hidden")) {
    closeModal();
  }
});
