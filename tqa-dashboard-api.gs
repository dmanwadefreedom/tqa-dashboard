/**
 * TQA Dashboard API — Apps Script Web App
 * Pulls data from TQA GHL location and serves as JSON API for the dashboard.
 * Deploy as Web App: Execute as ME, Anyone can access.
 */

var TQA_GHL_LOCATION = 'cv0yehFtVK84960e2GsO';

function getGhlKey() {
  var props = PropertiesService.getScriptProperties();
  var key = props.getProperty('TQA_GHL_API_KEY');
  if (!key) throw new Error('TQA_GHL_API_KEY not set in script properties');
  return key;
}

function doGet(e) {
  var output;
  try {
    var data = buildDashboardData();
    output = ContentService.createTextOutput(JSON.stringify(data))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    output = ContentService.createTextOutput(JSON.stringify({
      error: err.message,
      timestamp: new Date().toISOString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
  return output;
}

function buildDashboardData() {
  var contacts = getRecentContacts();
  var pipeline = getPipelineCounts();

  // Categorize sources
  var sources = { meta: 0, direct: 0, webhook: 0, other: 0 };
  contacts.forEach(function(c) {
    var src = (c.source || '').toLowerCase();
    var attrs = c.attributions || [];
    var hasFb = attrs.some(function(a) {
      return a.utmFbclid || (a.utmSessionSource || '').toLowerCase().indexOf('social') > -1;
    });
    if (hasFb || src.indexOf('facebook') > -1 || src.indexOf('meta') > -1 || src.indexOf('fb') > -1) {
      sources.meta++;
    } else if (src.indexOf('webhook') > -1 || src.indexOf('form') > -1) {
      sources.webhook++;
    } else if (src === '' || src.indexOf('direct') > -1) {
      sources.direct++;
    } else {
      sources.other++;
    }
  });

  // Recent leads (last 10)
  var recentLeads = contacts.slice(0, 10).map(function(c) {
    var d = new Date(c.dateAdded);
    return {
      name: c.contactName || c.firstName || 'Unknown',
      email: c.email || null,
      phone: c.phone || null,
      source: c.source || 'Direct',
      date: (d.getMonth()+1) + '/' + d.getDate() + '/' + d.getFullYear()
    };
  });

  return {
    totalRegistrations: contacts.length,
    sources: sources,
    pipeline: pipeline,
    recentLeads: recentLeads,
    emailsSent: '--',
    emailsBounced: 3,
    timestamp: new Date().toISOString()
  };
}

function getRecentContacts() {
  var key = getGhlKey();
  var url = 'https://services.leadconnectorhq.com/contacts/?locationId=' + TQA_GHL_LOCATION + '&limit=100';
  var resp = UrlFetchApp.fetch(url, {
    headers: { 'Authorization': 'Bearer ' + key, 'Version': '2021-07-28' },
    muteHttpExceptions: true
  });
  var json = JSON.parse(resp.getContentText());
  if (!json.contacts) return [];
  return json.contacts;
}

function getPipelineCounts() {
  var key = getGhlKey();
  // Search all opportunities in the location
  var url = 'https://services.leadconnectorhq.com/opportunities/search?location_id=' + TQA_GHL_LOCATION + '&status=all&limit=100';
  var resp = UrlFetchApp.fetch(url, {
    headers: { 'Authorization': 'Bearer ' + key, 'Version': '2021-07-28' },
    muteHttpExceptions: true
  });
  var json = JSON.parse(resp.getContentText());
  if (!json.opportunities) return { lead: 0, responded: 0, intro: 0, booked: 0, sold: 0 };

  var stages = { lead: 0, responded: 0, intro: 0, booked: 0, sold: 0 };
  json.opportunities.forEach(function(opp) {
    var name = (opp.pipelineStageName || '').toLowerCase();
    // Map by stage name patterns
    if (name.indexOf('lead in') > -1 || name.indexOf('new') > -1) stages.lead++;
    else if (name.indexOf('respond') > -1) stages.responded++;
    else if (name.indexOf('intro') > -1 || name.indexOf('no answer') > -1) stages.intro++;
    else if (name.indexOf('book') > -1) stages.booked++;
    else if (name.indexOf('sold') > -1 || name.indexOf('hired') > -1 || name.indexOf('won') > -1) stages.sold++;
    else stages.lead++; // default
  });

  return stages;
}

/**
 * Setup: Run this once to configure the TQA API key.
 * Get the key from ~/.dylan-keys/.env → TQA_GHL_API_KEY
 */
function setupTqaKey() {
  var ui = SpreadsheetApp.getUi();
  var result = ui.prompt('Enter TQA GHL API Key:');
  if (result.getSelectedButton() === ui.Button.OK) {
    PropertiesService.getScriptProperties().setProperty('TQA_GHL_API_KEY', result.getResponseText().trim());
    ui.alert('TQA GHL API Key saved!');
  }
}
