const quarterMonths = {
  Q1: [
    { name: "April", month: 4, offset: 0 },
    { name: "May", month: 5, offset: 0 },
    { name: "June", month: 6, offset: 0 },
  ],
  Q2: [
    { name: "July", month: 7, offset: 0 },
    { name: "August", month: 8, offset: 0 },
    { name: "September", month: 9, offset: 0 },
  ],
  Q3: [
    { name: "October", month: 10, offset: 0 },
    { name: "November", month: 11, offset: 0 },
    { name: "December", month: 12, offset: 0 },
  ],
  Q4: [
    { name: "January", month: 1, offset: 1 },
    { name: "February", month: 2, offset: 1 },
    { name: "March", month: 3, offset: 1 },
  ],
};

const quarterLabels = {
  Q1: "Quarter 1 (Apr - Jun)",
  Q2: "Quarter 2 (Jul - Sep)",
  Q3: "Quarter 3 (Oct - Dec)",
  Q4: "Quarter 4 (Jan - Mar)",
};

const state = {
  active: {
    financialYear: false,
    quarter: false,
    period: false,
  },
  financialYear: "",
  quarters: [],
  period: "",
  excelPath: "D:\\OneDrive\\Desktop\\pinecode rsi\\GST\\WORKING\\GST_REGISTER.xlsx",
  rootFolder: "",
  automateMailing: false,
  gmailAddress: "",
  gmailAppPassword: "",
};

const elements = {
  excelPathInput: document.querySelector("#excelPathInput"),
  browseButton: document.querySelector("#browseButton"),
  rootFolderInput: document.querySelector("#rootFolderInput"),
  browseFolderButton: document.querySelector("#browseFolderButton"),
  filePicker: document.querySelector("#filePicker"),
  financialYearToggle: document.querySelector("#financialYearToggle"),
  quarterToggle: document.querySelector("#quarterToggle"),
  periodToggle: document.querySelector("#periodToggle"),
  financialYearButton: document.querySelector("#financialYearButton"),
  quarterButton: document.querySelector("#quarterButton"),
  periodButton: document.querySelector("#periodButton"),
  financialYearMenu: document.querySelector("#financialYearMenu"),
  quarterMenu: document.querySelector("#quarterMenu"),
  periodMenu: document.querySelector("#periodMenu"),
  periodChips: document.querySelector("#periodChips"),
  payloadPreview: document.querySelector("#payloadPreview"),
  fetchButton: document.querySelector("#fetchButton"),
  automateMailingToggle: document.querySelector("#automateMailingToggle"),
  mailingFields: document.querySelector("#mailingFields"),
  emailSubject: document.querySelector("#emailSubject"),
  emailBody: document.querySelector("#emailBody"),
  resetEmailButton: document.querySelector("#resetEmailButton"),
  gmailAddress: document.querySelector("#gmailAddress"),
  gmailAppPassword: document.querySelector("#gmailAppPassword"),
  generateFoldersButton: document.querySelector("#generateFoldersButton"),
};

// Build year options around the current financial year.
function getFinancialYears() {
  const today = new Date();
  const currentYear = today.getMonth() >= 3 ? today.getFullYear() : today.getFullYear() - 1;
  return Array.from({ length: 4 }, (_, index) => {
    const year = currentYear - index;
    return `${year}-${String(year + 1).slice(-2)}`;
  });
}

// Convert FY label to its starting calendar year.
function getFyStartYear(financialYear) {
  return Number(financialYear.split("-")[0]);
}

// Resolve selected dropdown state into backend month/year periods.
function resolvePeriods() {
  if (!state.active.financialYear || !state.financialYear) {
    return [];
  }

  const fyStartYear = getFyStartYear(state.financialYear);
  const selectedQuarters = state.active.quarter && state.quarters.length
    ? state.quarters
    : Object.keys(quarterMonths);

  if (state.active.period && state.period && selectedQuarters.length === 1) {
    const month = quarterMonths[selectedQuarters[0]].find((item) => item.name === state.period);
    return month ? [formatPeriod(month, fyStartYear)] : [];
  }

  return selectedQuarters.flatMap((quarter) => (
    quarterMonths[quarter].map((month) => formatPeriod(month, fyStartYear))
  ));
}

// Format one month object for the Python automation layer.
function formatPeriod(month, fyStartYear) {
  const year = fyStartYear + month.offset;
  return {
    month: month.month,
    year,
    month_name: month.name.toUpperCase(),
    label: `${month.name.toUpperCase()} ${year}`,
  };
}

// Generate a smart, human-readable label for the selected period scenario
function getPeriodLabel() {
  if (state.active.period && state.period) {
    const periods = resolvePeriods();
    if (periods.length === 1) return periods[0].label; // e.g. "APRIL 2026"
  }
  if (state.active.quarter && state.quarters.length > 0) {
    const qStr = state.quarters.join(" & "); // e.g. "Q1 & Q2"
    return `${qStr} of FY ${state.financialYear}`;
  }
  if (state.active.financialYear && state.financialYear) {
    return `FY ${state.financialYear}`;
  }
  return "the selected periods";
}

// Generate the default email subject based on current period selection
function getDefaultSubject() {
  const periods = resolvePeriods();
  if (!periods.length) return "GSTR-2B Data - {CLIENT_NAME}";
  return `GSTR-2B Data for ${getPeriodLabel()} - {CLIENT_NAME}`;
}

// Generate the default email body based on current period selection
function getDefaultBody() {
  const periods = resolvePeriods();
  if (!periods.length) return "Dear {CLIENT_NAME},\n\nPlease find attached your GSTR-2B data.\n\nBest Regards,\n[Your Firm Name]";
  return `Dear {CLIENT_NAME},\n\nPlease find attached your GSTR-2B data for ${getPeriodLabel()}.\n\nBest Regards,\n[Your Firm Name]`;
}

// Reset the email template to its mathematically correct default
function resetEmailTemplate() {
  elements.emailSubject.value = getDefaultSubject();
  elements.emailBody.value = getDefaultBody();
}

// Render the option buttons for each dropdown menu.
function renderMenus() {
  renderOptionMenu(elements.financialYearMenu, getFinancialYears(), state.financialYear, "financialYear");
  renderOptionMenu(elements.quarterMenu, Object.keys(quarterLabels), state.quarters, "quarter");

  const selectedQuarter = state.quarters.length === 1 ? state.quarters[0] : "";
  const periodOptions = selectedQuarter ? quarterMonths[selectedQuarter].map((item) => item.name) : [];
  renderOptionMenu(elements.periodMenu, periodOptions, state.period, "period");
}

// Build a dropdown option list with selected check marks.
function renderOptionMenu(menu, options, selectedValue, fieldName) {
  menu.innerHTML = "";

  options.forEach((option) => {
    const button = document.createElement("button");
    const isQuarter = fieldName === "quarter";
    const label = isQuarter ? quarterLabels[option] : option;
    const isSelected = Array.isArray(selectedValue)
      ? selectedValue.includes(option)
      : selectedValue === option;

    button.type = "button";
    button.className = `dropdown-option${isSelected ? " is-selected" : ""}`;
    button.textContent = label;
    button.setAttribute("role", "option");
    button.setAttribute("aria-selected", String(isSelected));
    button.addEventListener("click", () => selectOption(fieldName, option));
    menu.appendChild(button);
  });
}

// Apply the selection rules for FY, quarter, and period.
function selectOption(fieldName, value) {
  if (fieldName === "financialYear") {
    state.financialYear = value;
    state.quarters = [];
    state.period = "";
  }

  if (fieldName === "quarter") {
    if (state.active.period) {
      state.quarters = [value];
      state.period = "";
    } else if (state.quarters.includes(value)) {
      state.quarters = state.quarters.filter((quarter) => quarter !== value);
    } else {
      state.quarters = [...state.quarters, value];
    }
  }

  if (fieldName === "period") {
    state.period = value;
  }

  if (fieldName !== "quarter" || state.active.period) {
    closeDropdowns();
  }

  render();
}

// Keep dependent toggles and values in a valid order.
function syncDependencies() {
  if (!state.active.financialYear) {
    state.financialYear = "";
    state.active.quarter = false;
    state.active.period = false;
  }

  if (!state.active.quarter) {
    state.quarters = [];
    state.active.period = false;
  }

  if (!state.active.period) {
    state.period = "";
  }

  if (state.active.period && state.quarters.length > 1) {
    state.quarters = [state.quarters[0]];
    state.period = "";
  }
}

// Update button labels, disabled states, chips, and JSON preview.
function render() {
  syncDependencies();
  renderMenus();

  elements.financialYearToggle.checked = state.active.financialYear;
  elements.quarterToggle.checked = state.active.quarter;
  elements.periodToggle.checked = state.active.period;

  elements.quarterToggle.disabled = !state.active.financialYear || !state.financialYear;
  elements.periodToggle.disabled = !state.active.quarter || state.quarters.length !== 1;

  elements.financialYearButton.disabled = !state.active.financialYear;
  elements.quarterButton.disabled = !state.active.quarter || !state.financialYear;
  elements.periodButton.disabled = !state.active.period || state.quarters.length !== 1;

  elements.financialYearButton.textContent = state.financialYear || "Select financial year";
  elements.quarterButton.textContent = getQuarterButtonText();
  elements.periodButton.textContent = state.period || "Select period";

  const resolvedPeriods = resolvePeriods();
  resetEmailTemplate(); // Reset email text whenever dropdowns change

  elements.automateMailingToggle.checked = state.automateMailing;
  elements.mailingFields.style.display = state.automateMailing ? "flex" : "none";

  const payload = buildPayload(resolvedPeriods);
  renderChips(resolvedPeriods);
  if (elements.payloadPreview) {
    elements.payloadPreview.textContent = JSON.stringify(payload, null, 2);
  }
  elements.fetchButton.disabled = resolvedPeriods.length === 0;
}

// Create the exact object shape the backend can consume later.
function buildPayload(resolvedPeriods) {
  return {
    excel_path: state.excelPath,
    financial_year: state.financialYear || null,
    use_financial_year: state.active.financialYear,
    use_quarter: state.active.quarter,
    use_period: state.active.period,
    quarters: state.active.quarter ? state.quarters : [],
    period: state.active.period ? state.period || null : null,
    resolved_periods: resolvedPeriods,
    automate_mailing: state.automateMailing,
    email_subject: elements.emailSubject.value,
    email_body: elements.emailBody.value,
    root_folder: state.rootFolder,
    gmail_address: state.gmailAddress,
    gmail_app_password: state.gmailAppPassword,
  };
}

// Show the selected quarters without allowing layout shift.
function getQuarterButtonText() {
  if (!state.quarters.length) {
    return "Select quarter";
  }

  return state.quarters.map((quarter) => quarterLabels[quarter]).join("\n");
}

// Show resolved month chips for user confirmation.
function renderChips(periods) {
  elements.periodChips.innerHTML = "";

  if (!periods.length) {
    const emptyChip = document.createElement("span");
    emptyChip.className = "period-chip is-empty";
    emptyChip.textContent = "No period selected";
    elements.periodChips.appendChild(emptyChip);
    return;
  }

  periods.forEach((period) => {
    const chip = document.createElement("span");
    chip.className = "period-chip";
    chip.textContent = period.label;
    elements.periodChips.appendChild(chip);
  });
}

// Open or close one dropdown at a time.
function toggleDropdown(fieldName) {
  const field = document.querySelector(`[data-field="${fieldName}"]`);
  const button = elements[`${fieldName}Button`];
  const isOpening = !field.classList.contains("is-open");

  closeDropdowns();
  if (isOpening && !button.disabled) {
    field.classList.add("is-open");
    button.setAttribute("aria-expanded", "true");
  }
}

// Close every dropdown and reset aria-expanded.
function closeDropdowns() {
  document.querySelectorAll(".period-field").forEach((field) => field.classList.remove("is-open"));
  elements.financialYearButton.setAttribute("aria-expanded", "false");
  elements.quarterButton.setAttribute("aria-expanded", "false");
  elements.periodButton.setAttribute("aria-expanded", "false");
}

elements.excelPathInput.addEventListener("input", (event) => {
  state.excelPath = event.target.value;
  render();
});

elements.rootFolderInput.addEventListener("input", (event) => {
  state.rootFolder = event.target.value;
  render();
});

elements.gmailAddress.addEventListener("input", (event) => {
  state.gmailAddress = event.target.value;
  localStorage.setItem("gst_gmailAddress", state.gmailAddress);
});

elements.gmailAppPassword.addEventListener("input", (event) => {
  state.gmailAppPassword = event.target.value;
  localStorage.setItem("gst_gmailAppPassword", state.gmailAppPassword);
});

elements.browseButton.addEventListener("click", () => {
  if (window.pywebview) {
    window.pywebview.api.select_excel_file().then((path) => {
      if (path) {
        const lowerPath = path.toLowerCase();
        if (!lowerPath.endsWith('.xlsx') && !lowerPath.endsWith('.xls')) {
          alert("Please select an Excel file (.xlsx or .xls)");
          return;
        }
        elements.excelPathInput.value = path;
        state.excelPath = path;
        render();
      }
    });
  } else {
    elements.filePicker.click();
  }
});

elements.browseFolderButton.addEventListener("click", () => {
  if (window.pywebview) {
    window.pywebview.api.select_folder().then((path) => {
      if (path) {
        elements.rootFolderInput.value = path;
        state.rootFolder = path;
        render();
      }
    });
  }
});

elements.generateFoldersButton.addEventListener("click", () => {
  const originalText = elements.generateFoldersButton.textContent;
  elements.generateFoldersButton.textContent = "Generating...";
  elements.generateFoldersButton.disabled = true;

  elements.generateFoldersButton.disabled = true;

  if (window.pywebview) {
    window.pywebview.api.generate_folders(state.excelPath, state.rootFolder).then((res) => {
      elements.generateFoldersButton.textContent = originalText;
      elements.generateFoldersButton.disabled = false;
      if (res === "SUCCESS") {
        alert("Client Folders generated successfully!");
      } else {
        alert(res);
      }
    });
  } else {
    setTimeout(() => {
      elements.generateFoldersButton.textContent = originalText;
      elements.generateFoldersButton.disabled = false;
      alert("Client Folders generated successfully! (Browser Mock)");
    }, 1000);
  }
});

elements.filePicker.addEventListener("change", (event) => {
  if (event.target.files.length > 0) {
    const file = event.target.files[0];
    const fileName = file.name.toLowerCase();
    
    if (!fileName.endsWith('.xlsx') && !fileName.endsWith('.xls')) {
      alert("Please select an Excel file (.xlsx or .xls)");
      event.target.value = ""; // Reset the hidden file picker
      return;
    }

    const val = event.target.value;
    elements.excelPathInput.value = val;
    state.excelPath = val;
    render();
  }
});

elements.financialYearToggle.addEventListener("change", (event) => {
  state.active.financialYear = event.target.checked;
  render();
});

elements.quarterToggle.addEventListener("change", (event) => {
  state.active.quarter = event.target.checked;
  render();
});

elements.periodToggle.addEventListener("change", (event) => {
  state.active.period = event.target.checked;
  render();
});

elements.financialYearButton.addEventListener("click", () => toggleDropdown("financialYear"));
elements.quarterButton.addEventListener("click", () => toggleDropdown("quarter"));
elements.periodButton.addEventListener("click", () => toggleDropdown("period"));

elements.automateMailingToggle.addEventListener("change", (event) => {
  state.automateMailing = event.target.checked;
  render();
});

elements.resetEmailButton.addEventListener("click", () => {
  resetEmailTemplate();
  const payload = buildPayload(resolvePeriods());
  if (elements.payloadPreview) elements.payloadPreview.textContent = JSON.stringify(payload, null, 2);
});

elements.emailSubject.addEventListener("input", () => {
  const payload = buildPayload(resolvePeriods());
  if (elements.payloadPreview) elements.payloadPreview.textContent = JSON.stringify(payload, null, 2);
});

elements.emailBody.addEventListener("input", () => {
  const payload = buildPayload(resolvePeriods());
  if (elements.payloadPreview) elements.payloadPreview.textContent = JSON.stringify(payload, null, 2);
});

elements.fetchButton.addEventListener("click", () => {
  const payload = buildPayload(resolvePeriods());
  
  const originalText = elements.fetchButton.textContent;
  elements.fetchButton.textContent = "Fetching Data... Please Wait";
  elements.fetchButton.disabled = true;

  if (window.pywebview) {
    window.pywebview.api.run_gstr2b_fetch(payload).then((res) => {
      console.log("Python response:", res);
      elements.fetchButton.textContent = originalText;
      elements.fetchButton.disabled = false;
      
      if (res && res.startsWith("ERROR:")) {
        alert(res.substring(7)); // Strip 'ERROR: ' prefix
      } else if (res === "SUCCESS") {
        alert("GSTR-2B Fetch Completed Successfully!");
      }
    });
  } else {
    console.log("GSTR-2B fetch payload", payload);
    setTimeout(() => {
      elements.fetchButton.textContent = originalText;
      elements.fetchButton.disabled = false;
    }, 2000);
  }
});

document.addEventListener("click", (event) => {
  if (!event.target.closest(".period-field")) {
    closeDropdowns();
  }
});

document.addEventListener("keydown", (event) => {
  if (event.key === "Escape") {
    closeDropdowns();
  }
});

// Initialize local storage credentials
const savedEmail = localStorage.getItem("gst_gmailAddress");
const savedPass = localStorage.getItem("gst_gmailAppPassword");
if (savedEmail) {
  state.gmailAddress = savedEmail;
  elements.gmailAddress.value = savedEmail;
}
if (savedPass) {
  state.gmailAppPassword = savedPass;
  elements.gmailAppPassword.value = savedPass;
}

render();
