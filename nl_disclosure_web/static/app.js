const statusArea = document.getElementById("status-area");
const jobsList = document.getElementById("jobs-list");
const scopeRadios = document.querySelectorAll("input[name='scope']");
const nlSelectBlock = document.getElementById("nl-select-block");
const fyOptions = document.getElementById("fy-options");
const basePathInput = document.getElementById("base-path");

function getSelectedValue(name) {
  const el = document.querySelector(`input[name='${name}']:checked`);
  return el ? el.value : null;
}

function toggleNlSelect() {
  const scope = getSelectedValue("scope");
  nlSelectBlock.style.display = scope === "Specific NL" ? "block" : "none";
}

function renderFyOptions(options) {
  if (!fyOptions) {
    return;
  }
  const selected = getSelectedValue("fiscal_year") || fyOptions.dataset.default || (options[0] || "");
  fyOptions.innerHTML = "";
  options.forEach((fy, idx) => {
    const label = document.createElement("label");
    label.className = "radio-pill";
    label.innerHTML = `
      <input type="radio" name="fiscal_year" value="${fy}" ${fy === selected || (!selected && idx === 0) ? "checked" : ""} />
      <span>${fy}</span>
    `;
    fyOptions.appendChild(label);
  });
}

async function refreshFyOptions() {
  const basePath = basePathInput ? basePathInput.value : "";
  const res = await fetch(`/api/fy-options?base_path=${encodeURIComponent(basePath)}`);
  const data = await res.json();
  renderFyOptions(data.options || []);
}

scopeRadios.forEach((radio) => radio.addEventListener("change", toggleNlSelect));
if (basePathInput) {
  basePathInput.addEventListener("change", refreshFyOptions);
}

toggleNlSelect();
refreshFyOptions();

async function fetchJobs() {
  const res = await fetch("/api/jobs");
  const jobs = await res.json();
  jobsList.innerHTML = "";

  if (!jobs.length) {
    jobsList.innerHTML = "<p class='muted'>No jobs yet.</p>";
    return;
  }

  jobs.forEach((job) => {
    const div = document.createElement("div");
    div.className = "job-row";
    div.innerHTML = `
      <div><strong>#${job.id}</strong>${job.kind} - ${job.status}</div>
      <div class="muted">${job.fiscal_year || ""} ${job.quarter || ""} | ${job.scope || ""} ${job.selected_nl || ""}</div>
      <button data-job="${job.id}" class="secondary">View Details</button>
      <div class="status" id="job-details-${job.id}"></div>
    `;
    jobsList.appendChild(div);
  });

  document.querySelectorAll("button[data-job]").forEach((btn) => {
    btn.addEventListener("click", async (event) => {
      const jobId = event.target.getAttribute("data-job");
      const area = document.getElementById(`job-details-${jobId}`);
      area.textContent = "Loading...";
      const res = await fetch(`/api/jobs/${jobId}`);
      const data = await res.json();
      const items = data.items || [];
      const links = items
        .filter((item) => item.output_path)
        .map((item) => {
          return `<div><a href="/api/job-items/${item.id}/download">Download ${item.nl_code}</a></div>`;
        })
        .join("");
      area.innerHTML = `${links}<pre>${JSON.stringify(data, null, 2)}</pre>`;
    });
  });
}

async function submitJob() {
  statusArea.textContent = "Submitting job...";

  const payload = {
    fiscal_year: getSelectedValue("fiscal_year"),
    quarter: Array.from(document.querySelectorAll("input[name='quarter']:checked")).map(el => el.value).join(","),
    scope: getSelectedValue("scope"),
    selected_nl: document.getElementById("nl-select").value,
    base_path: document.getElementById("base-path").value,
    output_path: document.getElementById("output-path").value,
  };

  const res = await fetch("/api/jobs", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });

  const data = await res.json();
  if (!res.ok) {
    statusArea.textContent = data.error || "Failed to start job";
    return;
  }

  statusArea.textContent = `Job #${data.job_id} started. Refreshing status...`;
  setTimeout(fetchJobs, 800);
}

async function submitBackup() {
  const backupStatus = document.getElementById("backup-status");
  backupStatus.textContent = "Starting backup download...";

  const quarters = Array.from(document.querySelectorAll("#backup-quarter-options input:checked"))
    .map((el) => el.value);

  const payload = {
    extractor_key: document.getElementById("extractor-select").value,
    year: document.getElementById("backup-year").value,
    quarters: quarters,
    output_root: document.getElementById("backup-output").value,
  };

  const res = await fetch("/api/backup", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  const data = await res.json();
  if (!res.ok) {
    backupStatus.textContent = data.error || "Failed to start backup";
    return;
  }

  backupStatus.textContent = `Backup job #${data.job_id} started.`;
  setTimeout(fetchJobs, 800);
}

document.getElementById("run-btn").addEventListener("click", submitJob);
document.getElementById("backup-btn").addEventListener("click", submitBackup);

// Interactive holographic card glow effect tracking cursor position
document.addEventListener("mousemove", (e) => {
  const cards = document.querySelectorAll(".card");
  cards.forEach((card) => {
    const rect = card.getBoundingClientRect();
    const x = e.clientX - rect.left;
    const y = e.clientY - rect.top;
    card.style.setProperty("--x", `${x}px`);
    card.style.setProperty("--y", `${y}px`);
  });
});

fetchJobs();
setInterval(fetchJobs, 12000);

