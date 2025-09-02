Office.onReady((info) => {
  console.log("Office.onReady called", info);
  
  if (info.host === Office.HostType.Excel) {
    // Hide sideload message, show app
    const sideloadMsg = document.getElementById("sideload-msg");
    const appBody = document.getElementById("app-body");
    
    if (sideloadMsg) sideloadMsg.style.display = "none";
    if (appBody) appBody.style.display = "flex";
    
    // Setup button handlers
    document.getElementById("saveConfig")?.addEventListener("click", saveConfiguration);
    document.getElementById("initSheets")?.addEventListener("click", initializeSheets);
    
    updateStatus("RubiRecruit loaded successfully!");
  }
});

function saveConfiguration() {
  const apiKey = (document.getElementById("apiKey") as HTMLInputElement)?.value;
  
  if (!apiKey) {
    updateStatus("Please enter Claude API key");
    return;
  }
  
  // Store in local storage for now
  localStorage.setItem("claudeApiKey", apiKey);
  updateStatus("Configuration saved!");
}

async function initializeSheets() {
  try {
    await Excel.run(async (context) => {
      const sheets = context.workbook.worksheets;
      
      const sheetNames = [
        "Position Configuration",
        "Document Mapping",
        "Candidate Evaluations",
        "Company Metrics",
        "Processing Log"
      ];
      
      for (const name of sheetNames) {
        sheets.add(name);
      }
      
      await context.sync();
      updateStatus(`Created ${sheetNames.length} sheets successfully!`);
    });
  } catch (error) {
    updateStatus(`Error: ${error}`);
  }
}

function updateStatus(message: string) {
  const statusEl = document.getElementById("status");
  if (statusEl) {
    statusEl.textContent = message;
  }
}