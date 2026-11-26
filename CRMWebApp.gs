/**
 * Private manager CRM web app for the existing real-estate lead workbook.
 * Add this as a NEW Apps Script file. Do not replace the form-to-n8n code.
 */
const CRM_APP = Object.freeze({
  SPREADSHEET_ID: '1uMD0XQHQ8SbA_Osyd0nNS_qt6rkoNwwZ7IPa5AGxayQ',
  LEADS_SHEET: 'ai triage',
  BOOKINGS_SHEET: 'bookings',
  AGENTS_SHEET: 'salespeople',
  TIMEZONE: 'Asia/Dubai'
});

const CRM_STAGES = Object.freeze([
  'NEW', 'Contact Attempted', 'Contacted', 'Viewing Scheduled',
  'Viewed', 'Negotiating', 'Won', 'Lost', 'Nurture'
]);

function doGet() {
  return HtmlService.createHtmlOutputFromFile('CRMIndex')
    .setTitle('Real Estate Manager CRM')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Data used by the manager dashboard. */
function getManagerDashboard() {
  const leadRows = crmReadRows_(CRM_APP.LEADS_SHEET);
  const bookingRows = crmReadRows_(CRM_APP.BOOKINGS_SHEET);
  const agentRows = crmReadRows_(CRM_APP.AGENTS_SHEET);

  const leads = leadRows.rows
    .filter(row => row.lead_id)
    .map(row => ({
      leadId: row.lead_id,
      customerName: row.customer_name || 'Unnamed lead',
      email: row.email || '',
      phone: row.phone || '',
      propertyType: row.property_type || '',
      location: row.location || '',
      budget: row.budget || '',
      requirements: row.requirements || '',
      priority: row.priority || 'Normal',
      summary: row.summary || '',
      leadStatus: row.lead_status || '',
      assignedAgent: row.assigned_agent || '',
      preferredSlot: row.preferred_slot_1 || '',
      crmStage: row.crm_stage || 'NEW',
      nextFollowUp: crmDateInput_(row.next_follow_up_at || ''),
      contactNotes: row.contact_notes || ''
    }))
    .reverse();

  const agentNames = {};
  const agents = agentRows.rows
    .filter(row => crmIsTrue_(row.active))
    .map(row => {
      const agent = {
        id: row.agent_id || '',
        name: row.name || row.agent_id || 'Agent',
        specialty: row.specialty || ''
      };
      if (agent.id) agentNames[agent.id] = agent.name;
      return agent;
    })
    .filter(agent => agent.id);

  const leadById = {};
  leads.forEach(lead => { leadById[lead.leadId] = lead; });

  const bookings = bookingRows.rows
    .filter(row => String(row.meeting_status || '').trim().toLowerCase() === 'confirmed')
    .map(row => {
      const lead = leadById[row.lead_id] || {};
      return {
        bookingId: row.booking_id || '',
        leadId: row.lead_id || '',
        customerName: lead.customerName || row.lead_id || 'Lead',
        agent: agentNames[row.assigned_agent] || row.assigned_agent || agentNames[lead.assignedAgent] || lead.assignedAgent || 'Unassigned',
        start: crmDateLabel_(row.confirmed_start || row.preferred_slot_1 || ''),
        status: row.meeting_status || ''
      };
    })
    .sort((a, b) => a.start.localeCompare(b.start));

  const pipeline = CRM_STAGES.map(stage => ({
    stage,
    count: leads.filter(lead => lead.crmStage === stage).length
  }));

  return {
    metrics: {
      totalLeads: leads.length,
      highPriority: leads.filter(lead => String(lead.priority).toLowerCase() === 'high').length,
      confirmedMeetings: bookings.length,
      activeAgents: agents.length,
      needsReview: leads.filter(lead =>
        !lead.assignedAgent || String(lead.leadStatus).toLowerCase() === 'needs review'
      ).length
    },
    pipeline,
    leads,
    agents,
    bookings
  };
}

/** Updates only manager-owned CRM fields; it does not send mail or create bookings. */
function updateManagerLead(payload) {
  payload = payload || {};
  const leadId = String(payload.leadId || '').trim();
  const stage = String(payload.crmStage || '').trim();
  const agentId = String(payload.assignedAgent || '').trim();
  const followUp = String(payload.nextFollowUp || '').trim();
  const notes = String(payload.contactNotes || '').trim().slice(0, 2000);

  if (!leadId) throw new Error('Lead ID is missing.');
  if (CRM_STAGES.indexOf(stage) === -1) throw new Error('Choose a valid CRM stage.');
  if (followUp && !/^\d{4}-\d{2}-\d{2}$/.test(followUp)) {
    throw new Error('Follow-up date must use YYYY-MM-DD.');
  }

  const activeAgents = crmReadRows_(CRM_APP.AGENTS_SHEET).rows
    .filter(row => crmIsTrue_(row.active));
  if (agentId && !activeAgents.some(row => String(row.agent_id) === agentId)) {
    throw new Error('Choose an active salesperson from the list.');
  }

  const sheet = crmGetSheet_(CRM_APP.LEADS_SHEET);
  const values = sheet.getDataRange().getDisplayValues();
  if (values.length < 2) throw new Error('No leads were found.');
  const headerMap = crmHeaderMap_(values[0]);
  const required = ['lead_id', 'crm_stage', 'assigned_agent', 'lead_status', 'next_follow_up_at', 'contact_notes'];
  required.forEach(key => {
    if (headerMap[key] === undefined) throw new Error('Missing column in ai triage: ' + key);
  });

  const rowIndex = values.findIndex((row, index) => index > 0 && String(row[headerMap.lead_id]).trim() === leadId);
  if (rowIndex < 1) throw new Error('Could not find lead ' + leadId + '. Refresh and try again.');

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheetRow = rowIndex + 1;
    sheet.getRange(sheetRow, headerMap.crm_stage + 1).setValue(stage);
    sheet.getRange(sheetRow, headerMap.assigned_agent + 1).setValue(agentId);
    sheet.getRange(sheetRow, headerMap.lead_status + 1).setValue(agentId ? 'Assigned' : 'Needs review');
    sheet.getRange(sheetRow, headerMap.next_follow_up_at + 1).setValue(followUp);
    sheet.getRange(sheetRow, headerMap.contact_notes + 1).setValue(notes);
  } finally {
    lock.releaseLock();
  }

  return { success: true, leadId: leadId, message: 'Lead updated.' };
}

function crmReadRows_(sheetName) {
  const sheet = crmGetSheet_(sheetName);
  const values = sheet.getDataRange().getDisplayValues();
  if (!values.length) return { headers: [], rows: [] };
  const headers = values[0].map(crmNormalizeHeader_);
  const rows = values.slice(1).map(row => {
    const record = {};
    headers.forEach((header, index) => { if (header) record[header] = String(row[index] || '').trim(); });
    return record;
  });
  return { headers: headers, rows: rows };
}

function crmGetSheet_(name) {
  const spreadsheet = SpreadsheetApp.openById(CRM_APP.SPREADSHEET_ID);
  const sheet = spreadsheet.getSheetByName(name);
  if (!sheet) throw new Error('Could not find the sheet tab named "' + name + '".');
  return sheet;
}

function crmHeaderMap_(headers) {
  const map = {};
  headers.forEach((header, index) => { map[crmNormalizeHeader_(header)] = index; });
  return map;
}

function crmNormalizeHeader_(value) {
  const header = String(value || '').trim().toLowerCase().replace(/\s+/g, '_');
  return header === 'assigned_agent_id' ? 'assigned_agent' : header;
}


function crmIsTrue_(value) {
  return value === true || String(value || '').trim().toLowerCase() === 'true';
}

function crmDateInput_(value) {
  const text = String(value || '').trim();
  const match = text.match(/^(\d{4}-\d{2}-\d{2})/);
  return match ? match[1] : '';
}

function crmDateLabel_(value) {
  const text = String(value || '').trim();
  if (!text) return 'Time not set';
  const hasZone = /(?:Z|[+-]\d{2}:?\d{2})$/i.test(text);
  if (hasZone) {
    const date = new Date(text);
    if (!isNaN(date.getTime())) {
      return Utilities.formatDate(date, CRM_APP.TIMEZONE, 'EEE, d MMM yyyy · h:mm a');
    }
  }
  const match = text.match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2}))?/);
  if (!match) return text;
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const hour = match[4] ? Number(match[4]) : null;
  const minute = match[5] || '00';
  const time = hour === null ? '' : ' · ' + ((hour % 12) || 12) + ':' + minute + ' ' + (hour >= 12 ? 'PM' : 'AM');
  return Number(match[3]) + ' ' + months[Number(match[2]) - 1] + ' ' + match[1] + time;
}
