// Default configuration (only used as fallbacks)
const DEFAULTS = {
  OCTO_STS_URL: 'https://octo-sts.dev/sts/exchange',
  IDENTITY_NAME: 'apps-script-sheets',
  GITHUB_API_BASE: 'https://api.github.com'
};

// Get configuration for the active sheet
function getConfig(sheetName) {
  const sheet = sheetName || SpreadsheetApp.getActiveSheet().getName();
  const props = PropertiesService.getDocumentProperties();
  const allConfigs = props.getProperty('SHEET_CONFIGS');

  if (!allConfigs) {
    return {
      SHEET_NAME: sheet,
      REPO_OWNER: null,
      REPO_NAME: null,
      IDENTITY_NAME: DEFAULTS.IDENTITY_NAME,
      OCTO_STS_URL: DEFAULTS.OCTO_STS_URL,
      GITHUB_API_BASE: DEFAULTS.GITHUB_API_BASE
    };
  }

  const configs = JSON.parse(allConfigs);
  const config = configs[sheet] || {};

  // Ensure sheet name matches repo owner/name
  if (config.REPO_OWNER && config.REPO_NAME) {
    const expectedName = config.REPO_OWNER + '/' + config.REPO_NAME;
    if (sheet !== expectedName) {
      try {
        const currentSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheet);
        if (currentSheet) {
          currentSheet.setName(expectedName);
          // Migrate config
          configs[expectedName] = configs[sheet];
          delete configs[sheet];
          props.setProperty('SHEET_CONFIGS', JSON.stringify(configs));
          return {
            SHEET_NAME: expectedName,
            REPO_OWNER: config.REPO_OWNER,
            REPO_NAME: config.REPO_NAME,
            IDENTITY_NAME: config.IDENTITY_NAME || DEFAULTS.IDENTITY_NAME,
            OCTO_STS_URL: DEFAULTS.OCTO_STS_URL,
            GITHUB_API_BASE: DEFAULTS.GITHUB_API_BASE
          };
        }
      } catch (e) {
        Logger.log('Could not auto-rename sheet: ' + e.toString());
      }
    }
  }

  return {
    SHEET_NAME: sheet,
    REPO_OWNER: config.REPO_OWNER || null,
    REPO_NAME: config.REPO_NAME || null,
    IDENTITY_NAME: config.IDENTITY_NAME || DEFAULTS.IDENTITY_NAME,
    OCTO_STS_URL: DEFAULTS.OCTO_STS_URL,
    GITHUB_API_BASE: DEFAULTS.GITHUB_API_BASE
  };
}

// Save configuration for a specific sheet
function saveConfig(config) {
  const currentSheet = SpreadsheetApp.getActiveSheet();
  const oldSheetName = currentSheet.getName();
  const props = PropertiesService.getDocumentProperties();
  const allConfigs = props.getProperty('SHEET_CONFIGS');

  const configs = allConfigs ? JSON.parse(allConfigs) : {};

  // Generate new sheet name from repo owner/name
  const newSheetName = config.REPO_OWNER + '/' + config.REPO_NAME;

  // If sheet name is changing, update the sheet and migrate config
  if (oldSheetName !== newSheetName) {
    try {
      currentSheet.setName(newSheetName);

      // Migrate config from old name to new name
      if (configs[oldSheetName]) {
        delete configs[oldSheetName];
      }
    } catch (e) {
      // If rename fails (duplicate name), just keep old name
      Logger.log('Could not rename sheet: ' + e.toString());
    }
  }

  const finalSheetName = currentSheet.getName();
  configs[finalSheetName] = {
    REPO_OWNER: config.REPO_OWNER || '',
    REPO_NAME: config.REPO_NAME || '',
    IDENTITY_NAME: config.IDENTITY_NAME || DEFAULTS.IDENTITY_NAME
  };

  props.setProperty('SHEET_CONFIGS', JSON.stringify(configs));
}

// Add menu to spreadsheet
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('GitHub PRs')
    .addItem('Configure...', 'showConfigDialog')
    .addSeparator()
    .addItem('Refresh Pull Requests', 'refreshPullRequests')
    .addItem('Apply Changes to GitHub', 'pushChangesToGitHub')
    .addItem('Show Pending Changes', 'showPendingChangesSummary')
    .addSeparator()
    .addItem('Show OIDC Token Info', 'showTokenInfo')
    .addToUi();

  // Auto-load PRs if configured, otherwise guide through setup
  autoLoadOrConfigure();
}

// Show summary of all pending changes
function showPendingChangesSummary() {
  const CONFIG = getConfig();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAME);

  if (!sheet) {
    SpreadsheetApp.getUi().alert('Sheet not found.');
    return;
  }

  const changes = collectPendingChanges(sheet);

  if (changes.length === 0) {
    SpreadsheetApp.getUi().alert('No pending changes.');
    return;
  }

  let summary = 'Pending Changes (' + changes.length + ' PR(s)):\n\n';

  for (let i = 0; i < changes.length; i++) {
    const change = changes[i];
    summary += 'PR #' + change.prNumber + ':\n';

    for (let j = 0; j < change.fields.length; j++) {
      const field = change.fields[j];
      summary += '  • ' + field.name + ': "' + field.oldValue + '" → "' + field.newValue + '"\n';
    }
    summary += '\n';
  }

  const ui = SpreadsheetApp.getUi();
  const result = ui.alert(
    'Pending Changes',
    summary + 'Would you like to apply these changes now?',
    ui.ButtonSet.YES_NO
  );

  if (result === ui.Button.YES) {
    pushChangesToGitHub();
  }
}

// Collect all pending changes from the sheet
function collectPendingChanges(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    return [];
  }

  const data = sheet.getRange(2, 1, lastRow - 1, 10).getValues();
  const backgrounds = sheet.getRange(2, 1, lastRow - 1, 10).getBackgrounds();

  const changes = [];
  const fieldNames = ['Number', 'Title', 'State', 'Author', 'Labels', 'Assignees', 'Auto-Merge', 'Created', 'Updated', 'URL'];

  for (let i = 0; i < data.length; i++) {
    const rowBg = backgrounds[i][0];

    // Skip rows without pending changes
    if (rowBg !== '#fff3cd') {
      continue;
    }

    const prNumber = data[i][0];
    const prChanges = {
      prNumber: prNumber,
      fields: []
    };

    // Check each editable column for changes (darker yellow)
    const editableCols = [1, 2, 4, 5, 6]; // Title, State, Labels, Assignees, Auto-Merge (0-indexed)

    for (let j = 0; j < editableCols.length; j++) {
      const col = editableCols[j];
      if (backgrounds[i][col] === '#ffc107') {
        const originalValue = getOriginalValue(sheet, prNumber, col + 1); // +1 for 1-indexed
        prChanges.fields.push({
          name: fieldNames[col],
          oldValue: originalValue || '',
          newValue: data[i][col] || ''
        });
      }
    }

    if (prChanges.fields.length > 0) {
      changes.push(prChanges);
    }
  }

  return changes;
}

// Automatically load PRs if configured, otherwise show configuration
function autoLoadOrConfigure() {
  const CONFIG = getConfig();

  // Check if basic configuration exists
  if (!CONFIG.REPO_OWNER || !CONFIG.REPO_NAME) {
    // Not configured - show configuration dialog
    SpreadsheetApp.getActiveSpreadsheet().toast('Welcome! Please configure your repository.', 'Setup Required', 5);
    // Use a small delay to allow the sheet to fully load before showing dialog
    Utilities.sleep(1000);
    showConfigDialog();
    return;
  }

  // Fully configured - auto-load PRs
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast('Loading pull requests...', 'GitHub PRs', 3);
    refreshPullRequests(false); // false = don't show alert, use toast instead
  } catch (error) {
    Logger.log('Auto-load error: ' + error.toString());
    SpreadsheetApp.getActiveSpreadsheet().toast('Failed to load PRs. Use menu to refresh manually.', 'Error', 5);
  }
}

// Triggered when spreadsheet is edited
function onEdit(e) {
  const sheet = e.source.getActiveSheet();
  const CONFIG = getConfig();

  // Only process edits on the configured PR sheet
  if (sheet.getName() !== CONFIG.SHEET_NAME) {
    return;
  }

  const row = e.range.getRow();
  const col = e.range.getColumn();

  // Skip header row
  if (row === 1) {
    return;
  }

  // Column indices (based on populateSpreadsheet headers)
  // ['Number', 'Title', 'State', 'Author', 'Labels', 'Assignees', 'Auto-Merge', 'Created', 'Updated', 'URL']
  const NUMBER_COL = 1;
  const TITLE_COL = 2;
  const STATE_COL = 3;
  const AUTHOR_COL = 4;
  const LABELS_COL = 5;
  const ASSIGNEES_COL = 6;
  const AUTO_MERGE_COL = 7;
  const CREATED_COL = 8;
  const UPDATED_COL = 9;
  const URL_COL = 10;

  // Read-only columns - revert any edits
  const READ_ONLY_COLS = [NUMBER_COL, AUTHOR_COL, CREATED_COL, UPDATED_COL, URL_COL];
  if (READ_ONLY_COLS.indexOf(col) !== -1) {
    // Revert the change
    if (e.oldValue !== undefined) {
      e.range.setValue(e.oldValue);
    } else {
      e.range.clearContent();
    }
    SpreadsheetApp.getActiveSpreadsheet().toast('This column is read-only and cannot be edited.', 'Read-Only Column', 3);
    return;
  }

  // Editable columns
  const EDITABLE_COLS = [TITLE_COL, STATE_COL, LABELS_COL, ASSIGNEES_COL, AUTO_MERGE_COL];

  if (EDITABLE_COLS.indexOf(col) !== -1) {
    // Get PR number and original value from hidden sheet
    const prNumber = sheet.getRange(row, NUMBER_COL).getValue();
    const cell = sheet.getRange(row, col);
    const originalValue = getOriginalValue(sheet, prNumber, col);
    const currentValue = cell.getValue() || '';

    // Check if value actually changed from original
    if (originalValue !== null && currentValue !== originalValue) {
      // Mark this specific cell and row as changed
      markRowForSync(sheet, row, col, originalValue);
    } else {
      // Value reverted to original - clear highlighting and note for this cell
      cell.setBackground(null);
      cell.clearNote();

      // Check if any other cells in this row are still changed
      checkAndClearRow(sheet, row);
    }
  }
}

// Check if any cells in row still have changes, clear row highlight if not
function checkAndClearRow(sheet, row) {
  const editableCols = [2, 3, 5, 6, 7]; // Title, State, Labels, Assignees, Auto-Merge
  let hasChanges = false;

  for (let i = 0; i < editableCols.length; i++) {
    const col = editableCols[i];
    const cell = sheet.getRange(row, col);
    const bg = cell.getBackground();

    // If any cell is highlighted (darker yellow), row has changes
    if (bg === '#ffc107') {
      hasChanges = true;
      break;
    }
  }

  // If no changes, clear the entire row background
  if (!hasChanges) {
    const range = sheet.getRange(row, 1, 1, sheet.getLastColumn());
    range.setBackground(null);
  }
}

// Mark a row as having pending changes (add visual indicator)
function markRowForSync(sheet, row, changedCol, originalValue) {
  const numCols = sheet.getLastColumn();

  // Get current backgrounds to preserve existing cell highlights
  const currentBgs = sheet.getRange(row, 1, 1, numCols).getBackgrounds()[0];

  // Set light yellow for cells that don't have dark yellow already
  for (let i = 0; i < currentBgs.length; i++) {
    if (currentBgs[i] !== '#ffc107') {
      currentBgs[i] = '#fff3cd';
    }
  }

  // Apply the updated backgrounds
  sheet.getRange(row, 1, 1, numCols).setBackgrounds([currentBgs]);

  // Highlight the changed cell in darker yellow and add note with original value
  if (changedCol) {
    const cell = sheet.getRange(row, changedCol);
    cell.setBackground('#ffc107');
    if (originalValue !== undefined) {
      cell.setNote('Original: ' + originalValue);
    }
  }
}

// Show configuration dialog
function showConfigDialog() {
  const config = getConfig();
  const currentSheet = config.SHEET_NAME;

  const html = `
    <style>
      body { font-family: Arial, sans-serif; padding: 10px; }
      label { display: block; margin-top: 10px; font-weight: bold; }
      input { width: 100%; padding: 5px; margin-top: 3px; box-sizing: border-box; }
      .help { font-size: 11px; color: #666; margin-top: 2px; }
      button { margin-top: 15px; padding: 8px 15px; margin-right: 5px; }
      .required { color: red; }
      .sheet-info {
        padding: 10px;
        background: #e8f0fe;
        border-radius: 4px;
        margin-bottom: 15px;
        font-weight: bold;
        color: #1967d2;
      }
    </style>

    <div class="sheet-info">
      Configuring sheet: ${currentSheet}
    </div>

    <form id="configForm">
      <label>GitHub Repository Owner <span class="required">*</span></label>
      <input type="text" id="repoOwner" value="${config.REPO_OWNER || ''}" required>
      <div class="help">e.g., "octocat" or your GitHub username</div>

      <label>GitHub Repository Name <span class="required">*</span></label>
      <input type="text" id="repoName" value="${config.REPO_NAME || ''}" required>
      <div class="help">e.g., "my-repo"</div>

      <label>Trust Policy Identity Name</label>
      <input type="text" id="identityName" value="${config.IDENTITY_NAME || DEFAULTS.IDENTITY_NAME}">
      <div class="help">Name of .sts.yaml file (without extension) in .github/chainguard/</div>

      <button type="submit">Save Configuration</button>
      <button type="button" onclick="google.script.host.close()">Cancel</button>
    </form>

    <script>
      document.getElementById('configForm').addEventListener('submit', function(e) {
        e.preventDefault();

        const config = {
          SHEET_NAME: '${currentSheet}',
          REPO_OWNER: document.getElementById('repoOwner').value.trim(),
          REPO_NAME: document.getElementById('repoName').value.trim(),
          IDENTITY_NAME: document.getElementById('identityName').value.trim()
        };

        if (!config.REPO_OWNER || !config.REPO_NAME) {
          alert('Repository owner and name are required');
          return;
        }

        google.script.run
          .withSuccessHandler(function() {
            alert('Configuration saved successfully!');
            google.script.host.close();
          })
          .withFailureHandler(function(error) {
            alert('Error saving configuration: ' + error.message);
          })
          .saveConfig(config);
      });
    </script>
  `;

  const htmlOutput = HtmlService.createHtmlOutput(html)
    .setWidth(500)
    .setHeight(380)
    .setTitle('GitHub PR Configuration');

  SpreadsheetApp.getUi().showModalDialog(htmlOutput, 'Configure GitHub Integration');
}

// Main entry point
function refreshPullRequests(showSuccessAlert) {
  try {
    const CONFIG = getConfig();

    // Validate configuration
    if (!CONFIG.REPO_OWNER || !CONFIG.REPO_NAME) {
      if (showSuccessAlert !== false) {
        SpreadsheetApp.getUi().alert('Please configure the repository first.\n\nGo to: GitHub PRs > Configure...');
      }
      return;
    }

    // Get OIDC token from Apps Script
    const oidcToken = getAppsScriptOIDCToken();
    if (!oidcToken) {
      throw new Error('Failed to obtain OIDC token');
    }

    // Exchange for GitHub token via octo-sts
    const githubToken = exchangeForGitHubToken(oidcToken, CONFIG);

    // Fetch pull requests (all states: open and closed)
    const prs = fetchPullRequests(githubToken, CONFIG);

    // Populate spreadsheet
    populateSpreadsheet(prs, CONFIG);

    // Only show alert if explicitly requested (manual refresh)
    if (showSuccessAlert !== false) {
      SpreadsheetApp.getUi().alert('Success! Loaded ' + prs.length + ' pull request(s)');
    } else {
      SpreadsheetApp.getActiveSpreadsheet().toast('Loaded ' + prs.length + ' pull request(s)', 'Success', 3);
    }
  } catch (error) {
    Logger.log('Error: ' + error.toString());
    // Only show alert if explicitly requested (manual refresh)
    if (showSuccessAlert !== false) {
      SpreadsheetApp.getUi().alert('Error: ' + error.toString());
    } else {
      SpreadsheetApp.getActiveSpreadsheet().toast('Failed to load PRs: ' + error.message, 'Error', 5);
    }
  }
}

// Debug function to inspect OIDC token
function showTokenInfo() {
  try {
    const CONFIG = getConfig();
    const token = ScriptApp.getIdentityToken();
    if (!token) {
      SpreadsheetApp.getUi().alert('Error: Could not get identity token. Make sure openid scope is enabled.');
      return;
    }

    const payload = decodeJWT(token);
    const identityName = CONFIG.IDENTITY_NAME || DEFAULTS.IDENTITY_NAME;
    const filePath = '.github/chainguard/' + identityName + '.sts.yaml';

    const stsYaml = 'issuer: ' + (payload.iss || 'https://accounts.google.com') + '\n' +
      'subject: "' + (payload.sub || 'YOUR_SUBJECT') + '"\n' +
      'audience: "' + (payload.aud || 'YOUR_AUDIENCE') + '"\n' +
      '\n' +
      'permissions:\n' +
      '  pull_requests: write\n' +
      '  issues: write';

    const html = `
      <style>
        body { font-family: Arial, sans-serif; padding: 15px; }
        h3 { margin-top: 0; color: #1a73e8; }
        .info { margin: 10px 0; }
        .label { font-weight: bold; color: #555; }
        .value { font-family: monospace; }
        pre {
          background: #f5f5f5;
          padding: 12px;
          border-radius: 4px;
          overflow: auto;
          font-family: 'Courier New', monospace;
          font-size: 13px;
          line-height: 1.4;
          white-space: pre;
          border: 1px solid #ddd;
        }
        .path {
          background: #e8f0fe;
          padding: 8px;
          border-radius: 4px;
          margin: 10px 0;
          font-family: monospace;
          font-size: 13px;
        }
        button {
          margin-top: 15px;
          padding: 8px 15px;
          background: #1a73e8;
          color: white;
          border: none;
          cursor: pointer;
          border-radius: 4px;
        }
        button:hover { background: #1557b0; }
      </style>

      <h3>OIDC Token Info</h3>

      <div class="info">
        <span class="label">Issuer:</span> <span class="value">${payload.iss || 'N/A'}</span>
      </div>
      <div class="info">
        <span class="label">Subject:</span> <span class="value">${payload.sub || 'N/A'}</span>
      </div>
      <div class="info">
        <span class="label">Audience:</span> <span class="value">${payload.aud || 'N/A'}</span>
      </div>
      <div class="info">
        <span class="label">Email:</span> <span class="value">${payload.email || 'N/A'}</span>
      </div>
      <div class="info">
        <span class="label">Expires:</span> <span class="value">${new Date(payload.exp * 1000).toLocaleString()}</span>
      </div>

      <h3 style="margin-top: 20px;">Trust Policy</h3>
      <p>Create this file in your repository:</p>
      <div class="path">${filePath}</div>
      <pre>${stsYaml}</pre>

      <button onclick="google.script.host.close()">Close</button>
    `;

    Logger.log('Full token payload: ' + JSON.stringify(payload, null, 2));

    const htmlOutput = HtmlService.createHtmlOutput(html)
      .setWidth(600)
      .setHeight(500)
      .setTitle('OIDC Token Information');

    SpreadsheetApp.getUi().showModalDialog(htmlOutput, 'OIDC Token Information');
  } catch (error) {
    SpreadsheetApp.getUi().alert('Error: ' + error.toString());
  }
}

// Get OIDC token from Apps Script
function getAppsScriptOIDCToken() {
  Logger.log('Generating OIDC token...');
  const token = ScriptApp.getIdentityToken();
  Logger.log('Successfully generated OIDC token');
  return token;
}

// Decode JWT to extract claims
function decodeJWT(token) {
  const parts = token.split('.');
  if (parts.length !== 3) {
    throw new Error('Invalid JWT format');
  }

  const payload = parts[1];
  const decoded = Utilities.newBlob(
    Utilities.base64Decode(payload, Utilities.Charset.UTF_8)
  ).getDataAsString();

  return JSON.parse(decoded);
}

// Exchange OIDC token for GitHub token via octo-sts
function exchangeForGitHubToken(oidcToken, CONFIG) {
  const scope = `${CONFIG.REPO_OWNER}/${CONFIG.REPO_NAME}`;
  const url = `${CONFIG.OCTO_STS_URL}?scope=${encodeURIComponent(scope)}&identity=${encodeURIComponent(CONFIG.IDENTITY_NAME)}`;

  const options = {
    method: 'post',
    headers: {
      'Authorization': `Bearer ${oidcToken}`,
      'Content-Type': 'application/json'
    },
    muteHttpExceptions: true
  };

  Logger.log('Exchanging OIDC token with octo-sts...');
  const response = UrlFetchApp.fetch(url, options);
  const responseCode = response.getResponseCode();
  const responseText = response.getContentText();

  if (responseCode !== 200) {
    Logger.log('octo-sts error response: ' + responseText);
    throw new Error(`octo-sts exchange failed (${responseCode}): ${responseText}`);
  }

  const data = JSON.parse(responseText);
  if (!data.token) {
    throw new Error('No token in octo-sts response');
  }

  Logger.log('Successfully obtained GitHub token');
  return data.token;
}

// Fetch pull requests from GitHub
function fetchPullRequests(githubToken, CONFIG, filters = {}) {
  const state = filters.state || 'all';
  const sort = filters.sort || 'created';
  const direction = filters.direction || 'desc';

  const url = `${CONFIG.GITHUB_API_BASE}/repos/${CONFIG.REPO_OWNER}/${CONFIG.REPO_NAME}/pulls?state=${state}&sort=${sort}&direction=${direction}`;

  const options = {
    method: 'get',
    headers: {
      'Authorization': `token ${githubToken}`,
      'Accept': 'application/vnd.github.v3+json',
      'User-Agent': 'Google-Apps-Script'
    },
    muteHttpExceptions: true
  };

  Logger.log('Fetching pull requests from GitHub...');
  const response = UrlFetchApp.fetch(url, options);
  const responseCode = response.getResponseCode();

  if (responseCode !== 200) {
    throw new Error(`GitHub API error (${responseCode}): ${response.getContentText()}`);
  }

  const prs = JSON.parse(response.getContentText());
  Logger.log(`Fetched ${prs.length} pull requests`);

  return prs.map(pr => ({
    number: pr.number,
    title: pr.title,
    state: pr.state,
    author: pr.user.login,
    labels: pr.labels.map(l => l.name).join(', '),
    assignees: pr.assignees.map(a => a.login).join(', '),
    auto_merge: pr.auto_merge ? 'enabled' : '',
    created_at: pr.created_at,
    updated_at: pr.updated_at,
    url: pr.html_url
  }));
}

// Fetch repository labels from GitHub
function fetchRepoLabels(githubToken, CONFIG) {
  const url = CONFIG.GITHUB_API_BASE + '/repos/' + CONFIG.REPO_OWNER + '/' + CONFIG.REPO_NAME + '/labels?per_page=100';

  const options = {
    method: 'get',
    headers: {
      'Authorization': 'token ' + githubToken,
      'Accept': 'application/vnd.github.v3+json',
      'User-Agent': 'Google-Apps-Script'
    },
    muteHttpExceptions: true
  };

  Logger.log('Fetching repository labels...');
  const response = UrlFetchApp.fetch(url, options);
  const responseCode = response.getResponseCode();

  if (responseCode !== 200) {
    Logger.log('Warning: Could not fetch labels: ' + response.getContentText());
    return [];
  }

  const labels = JSON.parse(response.getContentText());
  return labels.map(function (label) { return label.name; });
}

// Populate spreadsheet with PR data
function populateSpreadsheet(prs, CONFIG) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG.SHEET_NAME);

  // Create sheet if it doesn't exist
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_NAME);
  }

  // Clear existing content
  sheet.clear();

  // Write headers
  const headers = ['Number', 'Title', 'State', 'Author', 'Labels', 'Assignees', 'Auto-Merge', 'Created', 'Updated', 'URL'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#e8eaed');

  // Write PR data
  if (prs.length > 0) {
    const data = prs.map(pr => [
      pr.number,
      pr.title,
      pr.state,
      pr.author,
      pr.labels,
      pr.assignees,
      pr.auto_merge,
      pr.created_at,
      pr.updated_at,
      pr.url
    ]);

    sheet.getRange(2, 1, data.length, headers.length).setValues(data);
  }

  // Auto-resize columns
  for (let i = 1; i <= headers.length; i++) {
    sheet.autoResizeColumn(i);
  }

  // Make URL column clickable (set as links)
  if (prs.length > 0) {
    const urlColumn = headers.length;
    for (let i = 0; i < prs.length; i++) {
      const cell = sheet.getRange(i + 2, urlColumn);
      cell.setFormula(`=HYPERLINK("${prs[i].url}", "${prs[i].url}")`);
    }
  }

  // Add data validation dropdowns
  if (prs.length > 0) {
    // State column: open or closed
    const stateColumn = 3;
    const stateRange = sheet.getRange(2, stateColumn, prs.length, 1);
    const stateRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(['open', 'closed'], true)
      .setAllowInvalid(false)
      .build();
    stateRange.setDataValidation(stateRule);

    // Auto-Merge column: enabled or empty
    const autoMergeColumn = 7;
    const autoMergeRange = sheet.getRange(2, autoMergeColumn, prs.length, 1);
    const autoMergeRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(['enabled', ''], true)
      .setAllowInvalid(true)
      .build();
    autoMergeRange.setDataValidation(autoMergeRule);
  }

  // Store original values in a hidden sheet for change detection
  storeOriginalValues(ss, CONFIG.SHEET_NAME, prs);

  Logger.log('Spreadsheet populated successfully');
}

// Store original PR values in a hidden sheet
function storeOriginalValues(spreadsheet, sheetName, prs) {
  const hiddenSheetName = sheetName + '_Original';
  let hiddenSheet = spreadsheet.getSheetByName(hiddenSheetName);

  if (!hiddenSheet) {
    hiddenSheet = spreadsheet.insertSheet(hiddenSheetName);
    hiddenSheet.hideSheet();
  } else {
    hiddenSheet.clear();
  }

  // Store original values: PR Number, Title, State, Labels, Assignees, Auto-Merge
  const data = prs.map(function (pr) {
    return [pr.number, pr.title, pr.state, pr.labels, pr.assignees, pr.auto_merge];
  });

  if (data.length > 0) {
    hiddenSheet.getRange(1, 1, data.length, 6).setValues(data);
  }
}

// Get original value for a PR from hidden sheet
function getOriginalValue(sheet, prNumber, column) {
  const sheetName = sheet.getName();
  const hiddenSheetName = sheetName + '_Original';
  const hiddenSheet = sheet.getParent().getSheetByName(hiddenSheetName);

  if (!hiddenSheet) {
    return null;
  }

  const data = hiddenSheet.getDataRange().getValues();
  for (let i = 0; i < data.length; i++) {
    if (data[i][0] === prNumber) {
      // Column mapping: 2=Title, 3=State, 5=Labels, 6=Assignees, 7=Auto-Merge
      const colMap = { 2: 1, 3: 2, 5: 3, 6: 4, 7: 5 };
      return data[i][colMap[column]] || '';
    }
  }
  return null;
}

// Push changes from spreadsheet to GitHub
function pushChangesToGitHub() {
  try {
    const CONFIG = getConfig();

    // Validate configuration
    if (!CONFIG.REPO_OWNER || !CONFIG.REPO_NAME) {
      SpreadsheetApp.getUi().alert('Please configure the repository first.\n\nGo to: GitHub PRs > Configure...');
      return;
    }

    const ui = SpreadsheetApp.getUi();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(CONFIG.SHEET_NAME);

    if (!sheet) {
      ui.alert('Sheet "' + CONFIG.SHEET_NAME + '" not found.');
      return;
    }

    // Get all data
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      ui.alert('No data to sync.');
      return;
    }

    const data = sheet.getRange(2, 1, lastRow - 1, 10).getValues();
    const backgrounds = sheet.getRange(2, 1, lastRow - 1, 10).getBackgrounds();

    // Get OIDC token and exchange for GitHub token
    const oidcToken = getAppsScriptOIDCToken();
    const githubToken = exchangeForGitHubToken(oidcToken, CONFIG);

    let changeCount = 0;
    const errors = [];

    // Process rows with pending changes (yellow background)
    for (let i = 0; i < data.length; i++) {
      const rowBg = backgrounds[i][0];
      if (rowBg !== '#fff3cd') {
        continue; // Skip rows without pending changes
      }

      const prNumber = data[i][0];
      const title = data[i][1];
      const state = data[i][2];
      const labels = data[i][4];
      const assignees = data[i][5];
      const autoMerge = data[i][6];

      // Track which columns were changed (darker yellow)
      const changedCols = [];
      for (let j = 0; j < backgrounds[i].length; j++) {
        if (backgrounds[i][j] === '#ffc107') {
          changedCols.push(j);
        }
      }

      try {
        let updated = false;

        // Update PR title if Title column was changed (col index 1)
        if (changedCols.includes(1) && title) {
          updatePRTitle(githubToken, CONFIG, prNumber, title);
          updated = true;
        }

        // Update PR state if State column was changed (col index 2)
        if (changedCols.includes(2) && state && (state.toLowerCase() === 'closed' || state.toLowerCase() === 'open')) {
          updatePRState(githubToken, CONFIG, prNumber, state.toLowerCase());
          updated = true;
        }

        // Update labels if Labels column was changed (col index 4)
        if (changedCols.includes(4)) {
          updatePRLabels(githubToken, CONFIG, prNumber, labels || '');
          updated = true;
        }

        // Update assignees if Assignees column was changed (col index 5)
        if (changedCols.includes(5)) {
          updatePRAssignees(githubToken, CONFIG, prNumber, assignees || '');
          updated = true;
        }

        // Update auto-merge if Auto-Merge column was changed (col index 6)
        if (changedCols.includes(6)) {
          const enableAutoMerge = autoMerge && autoMerge.toLowerCase() === 'enabled';
          updatePRAutoMerge(githubToken, CONFIG, prNumber, enableAutoMerge);
          updated = true;
        }

        if (updated) {
          changeCount++;
          // Clear the background to indicate sync complete
          sheet.getRange(i + 2, 1, 1, sheet.getLastColumn()).setBackground(null);
        }
      } catch (error) {
        errors.push('PR #' + prNumber + ': ' + error.message);
        Logger.log('Error updating PR #' + prNumber + ': ' + error.toString());
      }
    }

    if (errors.length > 0) {
      ui.alert('Partially completed with errors:\n\n' + errors.join('\n\n') + '\n\nSuccessfully updated ' + changeCount + ' PR(s).');
    } else if (changeCount > 0) {
      SpreadsheetApp.getActiveSpreadsheet().toast('Successfully updated ' + changeCount + ' PR(s)', 'Success', 5);
    } else {
      ui.alert('No pending changes to push.');
    }

  } catch (error) {
    Logger.log('Error: ' + error.toString());
    SpreadsheetApp.getUi().alert('Error: ' + error.toString());
  }
}

// Update PR title on GitHub
function updatePRTitle(githubToken, CONFIG, prNumber, title) {
  const url = CONFIG.GITHUB_API_BASE + '/repos/' + CONFIG.REPO_OWNER + '/' + CONFIG.REPO_NAME + '/pulls/' + prNumber;

  const options = {
    method: 'patch',
    headers: {
      'Authorization': 'token ' + githubToken,
      'Accept': 'application/vnd.github.v3+json',
      'User-Agent': 'Google-Apps-Script'
    },
    payload: JSON.stringify({
      title: title
    }),
    muteHttpExceptions: true
  };

  Logger.log('Updating PR #' + prNumber + ' title to: ' + title);
  const response = UrlFetchApp.fetch(url, options);
  const responseCode = response.getResponseCode();

  if (responseCode !== 200) {
    throw new Error('GitHub API error (' + responseCode + '): ' + response.getContentText());
  }

  Logger.log('Successfully updated PR #' + prNumber + ' title');
}

// Update PR state (open/closed) on GitHub
function updatePRState(githubToken, CONFIG, prNumber, state) {
  const url = CONFIG.GITHUB_API_BASE + '/repos/' + CONFIG.REPO_OWNER + '/' + CONFIG.REPO_NAME + '/pulls/' + prNumber;

  const options = {
    method: 'patch',
    headers: {
      'Authorization': 'token ' + githubToken,
      'Accept': 'application/vnd.github.v3+json',
      'User-Agent': 'Google-Apps-Script'
    },
    payload: JSON.stringify({
      state: state
    }),
    muteHttpExceptions: true
  };

  Logger.log('Updating PR #' + prNumber + ' state to: ' + state);
  const response = UrlFetchApp.fetch(url, options);
  const responseCode = response.getResponseCode();

  if (responseCode !== 200) {
    throw new Error('GitHub API error (' + responseCode + '): ' + response.getContentText());
  }

  Logger.log('Successfully updated PR #' + prNumber);
}

// Future: Update PR labels on GitHub
function updatePRLabels(githubToken, CONFIG, prNumber, labels) {
  // Will use GitHub Issues API: PUT /repos/{owner}/{repo}/issues/{issue_number}/labels
  const url = CONFIG.GITHUB_API_BASE + '/repos/' + CONFIG.REPO_OWNER + '/' + CONFIG.REPO_NAME + '/issues/' + prNumber + '/labels';

  const labelArray = labels.split(',').map(function (l) { return l.trim(); }).filter(function (l) { return l; });

  const options = {
    method: 'put',
    headers: {
      'Authorization': 'token ' + githubToken,
      'Accept': 'application/vnd.github.v3+json',
      'User-Agent': 'Google-Apps-Script'
    },
    payload: JSON.stringify({
      labels: labelArray
    }),
    muteHttpExceptions: true
  };

  const response = UrlFetchApp.fetch(url, options);
  if (response.getResponseCode() !== 200) {
    throw new Error('Failed to update labels: ' + response.getContentText());
  }
}

// Update PR auto-merge on GitHub (uses GraphQL API)
function updatePRAutoMerge(githubToken, CONFIG, prNumber, enable) {
  // First, get the PR's node ID using REST API
  const restUrl = CONFIG.GITHUB_API_BASE + '/repos/' + CONFIG.REPO_OWNER + '/' + CONFIG.REPO_NAME + '/pulls/' + prNumber;
  const restOptions = {
    method: 'get',
    headers: {
      'Authorization': 'token ' + githubToken,
      'Accept': 'application/vnd.github.v3+json',
      'User-Agent': 'Google-Apps-Script'
    },
    muteHttpExceptions: true
  };

  const restResponse = UrlFetchApp.fetch(restUrl, restOptions);
  if (restResponse.getResponseCode() !== 200) {
    throw new Error('Failed to get PR details: ' + restResponse.getContentText());
  }

  const prData = JSON.parse(restResponse.getContentText());
  const pullRequestId = prData.node_id;

  // Use GraphQL API to enable/disable auto-merge
  const graphqlUrl = 'https://api.github.com/graphql';

  if (enable) {
    // Enable auto-merge with SQUASH method
    const query = JSON.stringify({
      query: 'mutation { enablePullRequestAutoMerge(input: {pullRequestId: "' + pullRequestId + '", mergeMethod: SQUASH}) { clientMutationId } }'
    });

    const options = {
      method: 'post',
      headers: {
        'Authorization': 'Bearer ' + githubToken,
        'Content-Type': 'application/json',
        'User-Agent': 'Google-Apps-Script'
      },
      payload: query,
      muteHttpExceptions: true
    };

    Logger.log('Enabling auto-merge for PR #' + prNumber);
    const response = UrlFetchApp.fetch(graphqlUrl, options);
    const responseCode = response.getResponseCode();
    const responseText = response.getContentText();

    if (responseCode !== 200) {
      throw new Error('Failed to enable auto-merge (' + responseCode + '): ' + responseText);
    }

    const result = JSON.parse(responseText);
    if (result.errors) {
      throw new Error('GraphQL error: ' + JSON.stringify(result.errors));
    }
  } else {
    // Disable auto-merge
    const query = JSON.stringify({
      query: 'mutation { disablePullRequestAutoMerge(input: {pullRequestId: "' + pullRequestId + '"}) { clientMutationId } }'
    });

    const options = {
      method: 'post',
      headers: {
        'Authorization': 'Bearer ' + githubToken,
        'Content-Type': 'application/json',
        'User-Agent': 'Google-Apps-Script'
      },
      payload: query,
      muteHttpExceptions: true
    };

    Logger.log('Disabling auto-merge for PR #' + prNumber);
    const response = UrlFetchApp.fetch(graphqlUrl, options);
    const responseCode = response.getResponseCode();
    const responseText = response.getContentText();

    if (responseCode !== 200) {
      throw new Error('Failed to disable auto-merge (' + responseCode + '): ' + responseText);
    }

    const result = JSON.parse(responseText);
    if (result.errors) {
      throw new Error('GraphQL error: ' + JSON.stringify(result.errors));
    }
  }
}

// Update PR assignees on GitHub
function updatePRAssignees(githubToken, CONFIG, prNumber, assignees) {
  // Will use GitHub Issues API: POST /repos/{owner}/{repo}/issues/{issue_number}/assignees
  const url = CONFIG.GITHUB_API_BASE + '/repos/' + CONFIG.REPO_OWNER + '/' + CONFIG.REPO_NAME + '/issues/' + prNumber + '/assignees';

  const assigneeArray = assignees.split(',').map(function (a) { return a.trim(); }).filter(function (a) { return a; });

  const options = {
    method: 'post',
    headers: {
      'Authorization': 'token ' + githubToken,
      'Accept': 'application/vnd.github.v3+json',
      'User-Agent': 'Google-Apps-Script'
    },
    payload: JSON.stringify({
      assignees: assigneeArray
    }),
    muteHttpExceptions: true
  };

  const response = UrlFetchApp.fetch(url, options);
  if (response.getResponseCode() !== 201) {
    throw new Error('Failed to update assignees: ' + response.getContentText());
  }
}
