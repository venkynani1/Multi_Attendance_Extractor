// The whole job from files to workbook. Runs in a Web Worker, or on the page if a browser blocks workers.
import { arrangeSessions, buildReport, columnsToNominations, decodeText, parseTeamsReport, reportFilename, rowsToNominations } from './attendance.js';

const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

/** The Excel library is large, so it's fetched only when it's needed. */
async function loadWorkbookTools() {
  try {
    return await import('./workbook.js');
  } catch {
    throw new Error('The Excel part of the app could not be loaded. Check your connection, refresh this page and try again.');
  }
}

async function loadNominations({ option, mode, file, ids, names }) {
  if (option !== 'Yes') return { nominations: null, duplicates: 0 };
  if (mode === 'paste') return columnsToNominations(ids, names);
  const { readSheetRows } = await loadWorkbookTools();
  const result = rowsToNominations(await readSheetRows(await file.arrayBuffer(), file.name));
  if (!result.nominations.length) {
    throw new Error(`No nominations were found in "${file.name}". It needs an Emp ID column and an Emp Name column.`);
  }
  return result;
}

export function createEngine() {
  let report = null;

  return {
    async extract({ files, nominations: source, minimumMinutes }, onProgress = () => {}) {
      report = null;
      const reports = [];
      for (const [index, file] of files.entries()) {
        onProgress({ text: `Reading file ${index + 1} of ${files.length}`, value: index, max: files.length });
        reports.push(parseTeamsReport(decodeText(await file.arrayBuffer()), file.name));
      }
      onProgress({ text: 'Matching employees' });
      const { sessions, skipped } = arrangeSessions(reports);
      const { nominations, duplicates } = await loadNominations(source);
      report = { ...buildReport({ sessions, nominations, minimumMinutes }), hasNominations: Boolean(nominations) };

      const notes = [];
      if (skipped.length) notes.push(`Skipped ${skipped.join(', ')} because it's the same report as another file.`);
      if (duplicates) notes.push(`Left out ${duplicates} repeated ${duplicates === 1 ? 'nomination' : 'nominations'}.`);
      const undated = sessions.filter((session) => !session.day).map((session) => session.filename);
      if (undated.length) notes.push(`No date was found in ${undated.join(', ')}.`);

      // Fetched now so that Export still works if a new version of the site is published in the meantime.
      loadWorkbookTools().catch(() => {});

      // Only what the screen shows is handed over. The full report stays here until Export or Reset.
      return {
        fileName: reportFilename(sessions),
        message: ['Attendance is ready. You can export the Excel report now.', ...notes].join(' '),
        report: {
          labels: report.labels,
          rowCount: report.rows.length,
          presentCount: report.rows.filter((row) => row.presentCount > 0).length,
          unmatchedCount: report.unmatched.length,
          previewRows: report.rows.slice(0, 5),
        },
      };
    },

    async exportFile(_, onProgress = () => {}) {
      if (!report) throw new Error('Extract the attendance again before exporting.');
      onProgress({ text: 'Preparing the Excel file' });
      const { buildWorkbook } = await loadWorkbookTools();
      const workbook = buildWorkbook(report, (value, max) => onProgress({ text: `Writing row ${value + 1} of ${max}`, value, max }));
      onProgress({ text: 'Saving the Excel file' });
      return new Blob([await workbook.xlsx.writeBuffer()], { type: XLSX_TYPE });
    },
  };
}
