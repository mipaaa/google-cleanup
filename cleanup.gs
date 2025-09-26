/**
* Trigger-friendly wrapper. Attach your Apps Script trigger to this.
* Runs with dryRun disabled to perform actual cleanup.
*/
function cleanUpTrigger() {
  cleanUp(false);
}

/**
* Orchestrator to run both Gmail and Drive cleanups.
* @param {boolean} dryRun If true, only logs actions without making changes.
* @param {number} gmailCutoffMonths Age threshold in months for Gmail queries (default 6)
* @param {number} driveCutoffMonths Age threshold in months for Drive files (default 3)
*/
function cleanUp(dryRun = true, gmailCutoffMonths = 6, driveCutoffMonths = 3) {
  const spreadsheetId = getPropertyByKey('CLEANUP_PARAMS_SPREADSHEET_ID');
  cleanUpGmail(spreadsheetId, dryRun, gmailCutoffMonths);
  cleanUpDrive(spreadsheetId, dryRun, driveCutoffMonths);
}

/**
* Gmail cleanup using queries fetched from a spreadsheet.
* @param {string} spreadsheetId Google Sheets document ID containing a sheet named 'gmail'.
* @param {boolean} dryRun When true, only logs actions.
* @param {number} cutoffMonths Age threshold in months for Gmail queries (default 6)
*/
function cleanUpGmail(spreadsheetId, dryRun = true, cutoffMonths = 6) {

  Logger.log(`Starting Gmail cleanup (dryRun=${dryRun})`);

  if (!spreadsheetId) {
    throw new Error('Missing spreadsheetId for Gmail cleanup. Provide a Google Sheets document ID.');
  }

  // Load query templates from the 'gmail' sheet, 1st column
  const queryTemplates = getSheetFirstColumnValues(spreadsheetId, 'gmail');

  // Dynamic cutoff in months (Gmail relative time)
  const months = Math.max(0, Number(cutoffMonths) || 6);
  const dateFilter = `older_than:${months}m`;
  const queries = queryTemplates.map(q => `${q} ${dateFilter}`);

  const BATCH_SIZE = 100;              // threads per search page
  const MAX_THREADS_PER_QUERY = 20000; // safety cap per query
  const MAX_PAGES_PER_QUERY = 200;     // safety cap on paging
  const INITIAL_BACKOFF_MS = 500;      // base sleep for retries
  const MAX_RETRIES = 5;               // retry attempts for transient errors

  const summary = {
    totalQueries: queries.length,
    processedQueries: 0,
    skippedQueries: 0,
    errors: 0,
    totalThreadsMatched: 0,
    totalThreadsActedOn: 0,
    perQuery: [] // { query, matched, actedOn, error }
  };

  if (!Array.isArray(queries) || !queries.length) {
    throw new Error('Queries must be a non-empty array.');
  }

  for (const rawQ of queries) {
    const q = typeof rawQ === 'string' ? rawQ.trim() : '';
    if (!q) {
      summary.skippedQueries++;
      summary.perQuery.push({ query: String(rawQ), matched: 0, actedOn: 0, error: 'Empty or invalid query' });
      continue;
    }

    let start = 0;
    let pages = 0;
    let matched = 0;
    let actedOn = 0;
    let hadError = null;

    Logger.log(`Starting query: "${q}"`);

    try {
      while (true) {
        if (pages >= MAX_PAGES_PER_QUERY) {
          Logger.log(`Stopped paging due to MAX_PAGES_PER_QUERY for "${q}"`);
          break;
        }
        if (matched >= MAX_THREADS_PER_QUERY) {
          Logger.log(`Stopped due to MAX_THREADS_PER_QUERY for "${q}"`);
          break;
        }

        const threads = withRetry(() => GmailApp.search(q, start, BATCH_SIZE), MAX_RETRIES, INITIAL_BACKOFF_MS);
        const count = threads.length;
        if (!count) break;

        matched += count;

        if (dryRun) {
          Logger.log(`(dryRun) "${q}" batch at ${start} -> ${count} threads`);
        } else {
          withRetry(() => {
            // Choose one:
            GmailApp.moveThreadsToTrash(threads);
            // GmailApp.moveThreadsToArchive(threads);
          }, MAX_RETRIES, INITIAL_BACKOFF_MS);
          actedOn += count;
          Logger.log(`Actioned ${count} threads for "${q}" (batch start ${start})`);
        }

        start += count;
        pages++;
        Utilities.sleep(500); // modest pacing
      }
    } catch (e) {
      hadError = e && e.message ? e.message : String(e);
      summary.errors++;
      Logger.log(`ERROR processing "${q}": ${hadError}`);
    }

    summary.processedQueries++;
    summary.totalThreadsMatched += matched;
    summary.totalThreadsActedOn += actedOn;
    summary.perQuery.push({
      query: q,
      matched,
      actedOn,
      error: hadError
    });
  }

  // Summary log
  Logger.log('---------- Cleanup Summary ----------');
  Logger.log(`Dry run: ${dryRun}`);
  Logger.log(`Queries: ${summary.processedQueries}/${summary.totalQueries} processed, ${summary.skippedQueries} skipped`);
  Logger.log(`Matched threads: ${summary.totalThreadsMatched}`);
  Logger.log(`Acted on threads: ${summary.totalThreadsActedOn}`);
  Logger.log(`Errors: ${summary.errors}`);
  for (const r of summary.perQuery) {
    Logger.log(`- "${r.query}" -> matched: ${r.matched}, actedOn: ${r.actedOn}${r.error ? `, error: ${r.error}` : ''}`);
  }
}

/**
* Drive cleanup using filename patterns fetched from a spreadsheet.
* Uses trashing (move to bin) rather than permanent delete for safety.
* @param {string} spreadsheetId Google Sheets document ID containing a sheet named 'drive'.
* @param {boolean} dryRun When true, only logs actions.
* @param {number} cutoffMonths Age threshold in months for Drive files (default 3)
*/
function cleanUpDrive(spreadsheetId, dryRun = true, cutoffMonths = 3) {
  
  // Compute cutoff timestamp (3 months ago, RFC3339)
  const cutoff = new Date();
  const months = Math.max(0, Number(cutoffMonths) || 3);
  cutoff.setMonth(cutoff.getMonth() - months);
  const cutoffIso = cutoff.toISOString();
  
  // Load filename substrings to match from the 'drive' sheet (first column)
  const nameSubstrings = getSheetFirstColumnValues(spreadsheetId, 'drive');

  const INITIAL_BACKOFF_MS = 500;
  const MAX_RETRIES = 5;

  let totalMatched = 0;
  let totalTrashed = 0;
  let totalErrors = 0;

  Logger.log(`Starting Drive cleanup older than ${cutoffIso} (dryRun=${dryRun})`);

  for (const needle of nameSubstrings) {
    const query = `modifiedDate < "${cutoffIso}" and title contains "${needle}" and trashed = false`;
    Logger.log(`Processing pattern: "${needle}" with query: ${query}`);

    let iter;
    try {
      iter = withRetry(() => DriveApp.searchFiles(query), MAX_RETRIES, INITIAL_BACKOFF_MS);
    } catch (e) {
      Logger.log(`ERROR initializing search for "${needle}": ${e && e.message ? e.message : String(e)}`);
      totalErrors++;
      continue;
    }

    let matched = 0;
    let trashed = 0;
    let errors = 0;
    let processedSinceSleep = 0;

    while (true) {
      let hasNext;
      try {
        hasNext = iter.hasNext();
      } catch (e) {
        Logger.log(`ERROR iterating results for "${needle}": ${e && e.message ? e.message : String(e)}`);
        errors++;
        break;
      }
      if (!hasNext) break;

      let file;
      try {
        file = iter.next();
      } catch (e) {
        Logger.log(`ERROR fetching next file for "${needle}": ${e && e.message ? e.message : String(e)}`);
        errors++;
        continue;
      }

      matched++;

      const name = file.getName();
      const id = file.getId();
      const lastUpdated = file.getLastUpdated();

      if (dryRun) {
        Logger.log(`(dryRun) Would trash file: ${name} (${id}), lastUpdated=${lastUpdated.toISOString()}`);
      } else {
        try {
          withRetry(() => file.setTrashed(true), MAX_RETRIES, INITIAL_BACKOFF_MS);
          trashed++;
        } catch (e) {
          Logger.log(`ERROR trashing ${name} (${id}): ${e && e.message ? e.message : String(e)}`);
          errors++;
        }
      }

      processedSinceSleep++;
      if (processedSinceSleep >= 50) {
        Utilities.sleep(500);
        processedSinceSleep = 0;
      }
    }

    totalMatched += matched;
    totalTrashed += trashed;
    totalErrors += errors;

    Logger.log(`Pattern "${needle}" -> matched: ${matched}, trashed: ${trashed}, errors: ${errors}`);
  }

  Logger.log('---------- Drive Cleanup Summary ----------');
  Logger.log(`Dry run: ${dryRun}`);
  Logger.log(`Patterns: ${nameSubstrings.join(', ')}`);
  Logger.log(`Total matched files: ${totalMatched}`);
  Logger.log(`Total trashed files: ${totalTrashed}`);
  Logger.log(`Total errors: ${totalErrors}`);
}

/**
* Retry helper with exponential backoff.
* Retries on transient errors (rate limits, service errors).
*/
function withRetry(fn, maxRetries, initialBackoffMs) {
  let attempt = 0;
  let backoff = Math.max(100, initialBackoffMs || 200);

  while (true) {
    try {
      return fn();
    } catch (e) {
      attempt++;
      const msg = e && e.message ? e.message : String(e);

      // Heuristic: retry only on transient-looking errors
      const transient =
        /Service invoked too many times|Rate Limit|Timeout|Internal error|Backend Error|Exceeded|quota/i.test(msg);

      if (attempt > maxRetries || !transient) {
        throw e;
      }

      Utilities.sleep(backoff);
      backoff = Math.min(backoff * 2, 10000); // cap backoff at 10s
    }
  }
}

/**
* Retrieve a string property value by key from Apps Script properties.
* Checks Script Properties first, then User Properties.
* @param {string} key Property name to look up
* @returns {string} Non-empty property value
*/
function getPropertyByKey(key) {
  if (!key) {
    throw new Error('Missing property key for getPropertyByKey');
  }
  const scriptProps = PropertiesService.getScriptProperties();
  const userProps = PropertiesService.getUserProperties();
  const fromScript = scriptProps && scriptProps.getProperty(key);
  const fromUser = !fromScript && userProps ? userProps.getProperty(key) : null;
  const value = fromScript || fromUser;
  if (!value) {
    throw new Error('Required property not found: ' + key);
  }
  return value;
}

/**
* Read first-column string values from a sheet, trimming whitespace and
* skipping blank lines and lines beginning with '#'.
* @param {string} spreadsheetId Google Sheets document ID
* @param {string} sheetName Sheet name to read
* @returns {string[]} Array of non-empty values from the first column
*/
function getSheetFirstColumnValues(spreadsheetId, sheetName) {
  if (!spreadsheetId) {
    throw new Error('Missing spreadsheetId for getSheetFirstColumnValues');
  }
  if (!sheetName) {
    throw new Error('Missing sheetName for getSheetFirstColumnValues');
  }
  const sheet = withRetry(() => SpreadsheetApp.openById(spreadsheetId).getSheetByName(sheetName), 3, 200);
  if (!sheet) {
    throw new Error("Sheet '" + sheetName + "' not found in spreadsheet " + spreadsheetId);
  }
  const rows = sheet.getDataRange().getValues();
  return rows
    .map(r => (r[0] != null ? String(r[0]).trim() : ''))
    .filter(s => s && !/^#/.test(s));
}
