
const WEBHOOK_URL = "https://hrleads.app.n8n.cloud/webhook/real-estate-enquiry";

function sendToN8N(e) {
  const answers = e.namedValues || {};

  function getAnswer(...labels) {
    for (const [key, value] of Object.entries(answers)) {
      if (labels.includes(key.trim().toLowerCase())) {
        return Array.isArray(value) ? value[0] || "" : value || "";
      }
    }
    return "";
  }

  const payload = {
    customer_name: getAnswer("customer name", "customer namer"),
    email: getAnswer("email address"),
    phone: getAnswer("phone number"),
    property_type: getAnswer("property type"),
    location: getAnswer("preferred location"),
    budget: getAnswer("budget (aed)"),
   requirements: getAnswer("additional requirements"),
   preferred_slot_1: getAnswer("preferred viewing slot 1 (dubai time, yyyy-mm-dd hh:mm)")
  };

  UrlFetchApp.fetch(WEBHOOK_URL, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(payload)
  });
}

function createSubmitTrigger() {
  ScriptApp.newTrigger("sendToN8N")
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onFormSubmit()
    .create();
}
