<template>
  <div class="attendance-page">
    <div class="background-grid"></div>
    <main class="report-shell">
      <header class="hero-section">
        <div class="hero-copy">
          <span class="hero-badge"><Sparkles :size="15" /> Smart Attendance Extractor</span>
          <h1>Attendance Report Generator</h1>
          <p>Turn one or more Microsoft Teams attendance reports into a single Excel sheet, in the order of your nominations.</p>
        </div>
        <aside class="hero-visual" aria-label="Workflow preview">
          <div class="hero-card-row">
            <Upload :size="20" />
            <div>
              <strong>CSV Upload</strong>
              <span>{{ selectedFilesCount }} attendance files</span>
            </div>
          </div>
          <div class="hero-card-row">
            <Users :size="20" />
            <div>
              <strong>Nomination Match</strong>
              <span>{{ nominationSummary }}</span>
            </div>
          </div>
          <div class="hero-card-row">
            <FileSpreadsheet :size="20" />
            <div>
              <strong>Excel Export</strong>
              <span>{{ exportReady ? 'Ready' : 'Pending extraction' }}</span>
            </div>
          </div>
        </aside>
      </header>

      <section class="stepper-card" aria-label="Report progress">
        <div
          v-for="step in stepItems"
          :key="step.id"
          :class="['step-item', { active: activeStep === step.id, complete: step.id < activeStep }]"
        >
          <span class="step-icon">
            <component :is="step.icon" :size="17" />
          </span>
          <span>{{ step.label }}</span>
        </div>
      </section>

      <div v-if="errorMessage" class="notice notice-error">
        <XCircle :size="18" />
        <span>{{ errorMessage }}</span>
      </div>
      <div v-if="successMessage" class="notice notice-success">
        <CheckCircle :size="18" />
        <span>{{ successMessage }}</span>
      </div>

      <section class="dashboard-card">
        <div class="section-heading">
          <div>
            <h2>Teams Attendance</h2>
            <p>Add every session of the training together. Each file becomes one date in the report.</p>
          </div>
        </div>

        <label class="drop-zone" @dragover.prevent @drop.prevent="addAttendanceFiles($event.dataTransfer.files)">
          <Upload :size="28" />
          <strong>Drop Teams CSV files here or browse</strong>
          <span>You can choose several files at once</span>
          <input ref="teamsInput" type="file" accept=".csv,text/csv" multiple @change="addAttendanceFiles($event.target.files)" />
        </label>

        <div v-if="attendanceFiles.length" class="file-panel">
          <div class="file-panel-header">
            <strong>{{ selectedFilesCount }} {{ selectedFilesCount === 1 ? 'file' : 'files' }} selected</strong>
            <span v-if="selectedFilesCount > 1">Status will be YES for people present in at least 80% of the sessions.</span>
          </div>
          <div class="file-chip-grid">
            <div v-for="(file, index) in attendanceFiles" :key="`${file.name}-${index}`" class="file-chip">
              <FileCheck :size="17" />
              <div>
                <strong>{{ file.name }}</strong>
                <span>{{ formatFileSize(file.size) }}</span>
              </div>
              <button type="button" aria-label="Remove file" @click.stop="removeAttendanceFile(index)">
                <XCircle :size="16" />
              </button>
            </div>
          </div>
        </div>
      </section>

      <section v-if="attendanceFiles.length" class="dashboard-card options-card">
        <div class="section-heading">
          <div>
            <h2>Report Options</h2>
            <p>Choose nomination matching and the minimum duration required for Present.</p>
          </div>
        </div>

        <div class="options-grid">
          <div class="field-group">
            <span class="field-label">Do you have nominations?</span>
            <div class="segmented">
              <button type="button" :class="{ selected: nominationOption === 'Yes' }" @click="handleNominationOptionChange('Yes')">
                <CheckCircle :size="16" />
                Yes
              </button>
              <button type="button" :class="{ selected: nominationOption === 'No' }" @click="handleNominationOptionChange('No')">
                <XCircle :size="16" />
                No
              </button>
            </div>
          </div>

          <div class="field-group">
            <span class="field-label">Minimum Stay</span>
            <div class="duration-pills">
              <button
                v-for="duration in [0, 15, 30, 45, 60]"
                :key="duration"
                type="button"
                :class="{ selected: minDurationStay === duration }"
                @click="minDurationStay = duration"
              >
                <Timer :size="15" />
                {{ duration }} mins
              </button>
            </div>
          </div>

          <p v-if="nominationOption === 'No'" class="field-note">The report will be in alphabetical order of name.</p>

          <div v-if="nominationOption === 'Yes'" class="nomination-upload">
            <span class="field-label">How do you want to add them?</span>
            <div class="segmented">
              <button type="button" :class="{ selected: nominationMode === 'upload' }" @click="setNominationMode('upload')">
                <Upload :size="16" />
                Upload file
              </button>
              <button type="button" :class="{ selected: nominationMode === 'paste' }" @click="setNominationMode('paste')">
                <ClipboardPaste :size="16" />
                Paste columns
              </button>
            </div>

            <template v-if="nominationMode === 'upload'">
              <label class="excel-zone" @dragover.prevent @drop.prevent="setNominationFile($event.dataTransfer.files[0])">
                <FileSpreadsheet :size="24" />
                <strong>Upload nomination file</strong>
                <span>Excel (.xlsx) or CSV with Emp ID and Emp Name columns</span>
                <input ref="nominationInput" type="file" accept=".xlsx,.csv" @change="setNominationFile($event.target.files[0])" />
              </label>
              <div v-if="nominationFile" class="nomination-chip">
                <FileSpreadsheet :size="17" />
                <div>
                  <strong>{{ nominationFile.name }}</strong>
                  <span>{{ formatFileSize(nominationFile.size) }}</span>
                </div>
                <button type="button" aria-label="Remove nomination file" @click="setNominationFile(null)">
                  <XCircle :size="16" />
                </button>
              </div>
            </template>

            <template v-else>
              <div class="paste-grid">
                <label class="paste-column">
                  <span class="field-label">Emp ID</span>
                  <textarea
                    v-model="pastedIds"
                    rows="9"
                    spellcheck="false"
                    placeholder="Paste the Emp ID column"
                    @paste="handlePaste"
                    @input="clearReport"
                  ></textarea>
                </label>
                <label class="paste-column">
                  <span class="field-label">Emp Name</span>
                  <textarea
                    v-model="pastedNames"
                    rows="9"
                    spellcheck="false"
                    placeholder="Paste the Emp Name column"
                    @paste="handlePaste"
                    @input="clearReport"
                  ></textarea>
                </label>
              </div>
              <p :class="['field-note', { problem: pasteCheck.problem }]">{{ pasteCheck.text }}</p>
            </template>
          </div>
        </div>
      </section>

      <section class="command-card">
        <div class="action-bar">
          <button type="button" class="btn btn-primary" :disabled="!canExtract || loading || exporting" @click="prepareFinalAttendance">
            <span v-if="loading" class="spinner"></span>
            <FileCheck v-else :size="18" />
            {{ loading ? 'Extracting...' : 'Extract Attendance' }}
          </button>
          <button type="button" class="btn btn-secondary" :disabled="!exportReady || loading || exporting" @click="exportExcel">
            <Download :size="18" />
            Export Excel
          </button>
          <button type="button" class="btn btn-danger-ghost" :disabled="loading || exporting" @click="resetForm">
            <RotateCcw :size="18" />
            Reset
          </button>
        </div>
        <div v-if="progress" class="progress-line" role="status">
          <span>{{ progress.text }}</span>
          <progress :value="progress.value" :max="progress.max || 1"></progress>
        </div>
      </section>

      <section v-if="exportReady" class="summary-grid">
        <div class="summary-card" style="--delay: 0ms">
          <Users :size="22" />
          <strong>{{ summary.totalNominatedEmployees }}</strong>
          <span>Total Employees</span>
          <small>Rows in final report</small>
        </div>
        <div class="summary-card" style="--delay: 70ms">
          <FileCheck :size="22" />
          <strong>{{ summary.totalUploadedAttendanceFiles }}</strong>
          <span>Uploaded Sessions</span>
          <small>Teams sessions processed</small>
        </div>
        <div class="summary-card" style="--delay: 140ms">
          <CheckCircle :size="22" />
          <strong>{{ summary.presentCount }}</strong>
          <span>Present At Least Once</span>
          <small>Met stay threshold</small>
        </div>
        <div class="summary-card" style="--delay: 210ms">
          <XCircle :size="22" />
          <strong>{{ summary.absentCount }}</strong>
          <span>Never Present</span>
          <small>No Show in every session</small>
        </div>
        <div class="summary-card" style="--delay: 280ms">
          <Sparkles :size="22" />
          <strong>{{ summary.unmatchedRecordsCount }}</strong>
          <span>Unmatched Records</span>
          <small>Outside nomination list</small>
        </div>
      </section>

      <section class="dashboard-card preview-card">
        <div class="section-heading">
          <div>
            <h2>Preview of extracted report</h2>
            <p>{{ exportReady ? `First ${previewRows.length} of ${report.rowCount} rows. File name: ${fileName}` : 'Extract attendance to preview the report structure.' }}</p>
          </div>
        </div>
        <div v-if="previewRows.length" class="preview-table-wrap">
          <table class="preview-table">
            <thead>
              <tr>
                <th>Emp_Id</th>
                <th>Emp_Name</th>
                <template v-for="label in report.labels" :key="label">
                  <th>{{ label }}</th>
                  <th>Duration</th>
                </template>
                <th v-if="report.labels.length > 1">Status</th>
              </tr>
            </thead>
            <tbody>
              <tr v-for="(row, index) in previewRows" :key="index">
                <td>{{ row.id }}</td>
                <td>{{ row.name }}</td>
                <template v-for="item in row.attendance" :key="item.label">
                  <td><span :class="['status-badge', item.status === 'Present' ? 'present' : 'absent']">{{ item.status }}</span></td>
                  <td>{{ formatDuration(item.minutes) }}</td>
                </template>
                <td v-if="report.labels.length > 1">
                  <span :class="['status-badge', row.criteria === 'YES' ? 'present' : 'absent']">{{ row.criteria }}</span>
                </td>
              </tr>
            </tbody>
          </table>
        </div>
        <div v-else class="empty-state">
          <FileSpreadsheet :size="30" />
          <strong>No preview yet</strong>
          <span>Your extracted rows will appear here after processing.</span>
        </div>
      </section>
    </main>
  </div>
</template>

<script>
import {
  CheckCircle,
  ClipboardPaste,
  Download,
  FileCheck,
  FileSpreadsheet,
  RotateCcw,
  Sparkles,
  Timer,
  Upload,
  Users,
  XCircle,
} from 'lucide-vue-next';
import { CancelledError, createClient } from '../lib/client.js';
import { columnsToNominations, pastedRows, rowsToNominations } from '../lib/nominations.js';
import { formatDuration } from '../lib/text.js';

const PROGRESS_DELAY = 400; // quick jobs finish without showing the progress line

const emptyForm = () => ({
  attendanceFiles: [],
  nominationOption: '',
  nominationMode: 'upload',
  nominationFile: null,
  pastedIds: '',
  pastedNames: '',
  minDurationStay: 0,
  report: null,
  fileName: '',
  loading: false,
  exporting: false,
  progress: null,
  errorMessage: '',
  successMessage: '',
});

export default {
  name: 'AttendanceReportGenerator',
  components: {
    CheckCircle,
    ClipboardPaste,
    Download,
    FileCheck,
    FileSpreadsheet,
    RotateCcw,
    Sparkles,
    Timer,
    Upload,
    Users,
    XCircle,
  },
  data: emptyForm,
  computed: {
    exportReady() {
      return Boolean(this.report);
    },
    selectedFilesCount() {
      return this.attendanceFiles.length;
    },
    nominationsReady() {
      if (this.nominationOption === 'No') return true;
      if (this.nominationOption !== 'Yes') return false;
      return this.nominationMode === 'upload' ? Boolean(this.nominationFile) : !this.pasteCheck.problem && this.pasteCheck.count > 0;
    },
    canExtract() {
      return this.attendanceFiles.length > 0 && this.nominationsReady;
    },
    nominationSummary() {
      if (!this.nominationOption) return 'Awaiting selection';
      if (this.nominationOption === 'No') return 'Alphabetical order';
      return this.nominationMode === 'upload' ? 'From file' : 'Pasted columns';
    },
    pasteCheck() {
      if (!this.pastedIds.trim() && !this.pastedNames.trim()) {
        return { count: 0, problem: false, text: 'Paste each column in its box, or copy both columns together and paste them in either box.' };
      }
      try {
        const { nominations, duplicates } = columnsToNominations(this.pastedIds, this.pastedNames);
        const removed = duplicates ? ` ${duplicates} repeated ${duplicates === 1 ? 'entry' : 'entries'} will be left out.` : '';
        return { count: nominations.length, problem: false, text: `${nominations.length} nominations ready.${removed}` };
      } catch (error) {
        return { count: 0, problem: true, text: error.message };
      }
    },
    summary() {
      const { rowCount, presentCount, unmatchedCount, labels } = this.report;
      return {
        totalNominatedEmployees: rowCount,
        totalUploadedAttendanceFiles: labels.length,
        presentCount,
        absentCount: rowCount - presentCount,
        unmatchedRecordsCount: unmatchedCount,
      };
    },
    previewRows() {
      return this.report ? this.report.previewRows : [];
    },
    activeStep() {
      if (this.exportReady) return 4;
      if (this.loading || (this.attendanceFiles.length && this.nominationsReady)) return 3;
      return this.attendanceFiles.length ? 2 : 1;
    },
    stepItems() {
      return [
        { id: 1, label: 'Upload Files', icon: Upload },
        { id: 2, label: 'Nominations', icon: Users },
        { id: 3, label: 'Extract', icon: FileCheck },
        { id: 4, label: 'Export', icon: Download },
      ];
    },
  },
  watch: {
    minDurationStay() {
      this.clearReport();
    },
  },
  created() {
    this.client = createClient();
  },
  beforeUnmount() {
    this.client.clear();
  },
  methods: {
    formatDuration,

    clearReport() {
      this.client.clear();
      this.report = null;
      this.errorMessage = '';
      this.successMessage = '';
    },

    showError(message) {
      this.errorMessage = message;
      this.successMessage = '';
    },

    addAttendanceFiles(fileList) {
      const files = Array.from(fileList || []);
      if (this.$refs.teamsInput) this.$refs.teamsInput.value = '';
      if (!files.length) return;
      this.clearReport();
      this.client.warmUp();
      const invalid = files.find((file) => !/\.csv$/i.test(file.name));
      if (invalid) {
        this.showError(`"${invalid.name}" isn't a CSV file. Download the attendance report from Teams as CSV.`);
        return;
      }
      const known = new Set(this.attendanceFiles.map((file) => `${file.name}|${file.size}`));
      this.attendanceFiles = [...this.attendanceFiles, ...files.filter((file) => !known.has(`${file.name}|${file.size}`))];
    },

    removeAttendanceFile(index) {
      this.attendanceFiles = this.attendanceFiles.filter((_, fileIndex) => fileIndex !== index);
      this.clearReport();
    },

    formatFileSize(bytes) {
      const size = Number(bytes || 0);
      if (size < 1024) return `${size} B`;
      if (size < 1024 * 1024) return `${(size / 1024).toFixed(1)} KB`;
      return `${(size / (1024 * 1024)).toFixed(1)} MB`;
    },

    handleNominationOptionChange(option) {
      this.nominationOption = option;
      this.clearReport();
    },

    setNominationMode(mode) {
      this.nominationMode = mode;
      this.clearReport();
    },

    setNominationFile(file) {
      if (this.$refs.nominationInput) this.$refs.nominationInput.value = '';
      this.clearReport();
      if (file && !/\.(xlsx|csv)$/i.test(file.name)) {
        this.showError(`"${file.name}" can't be read. Save it as .xlsx or .csv and upload it again.`);
        return;
      }
      this.nominationFile = file || null;
    },

    /** Both columns copied together fill both boxes; a single column is pasted as usual. */
    handlePaste(event) {
      const rows = pastedRows(event.clipboardData ? event.clipboardData.getData('text') : '').filter((row) => row.some(Boolean));
      if (rows.filter((row) => row.filter(Boolean).length > 1).length < rows.length / 2) return;
      const { nominations } = rowsToNominations(rows, { keepDuplicates: true });
      if (!nominations.length) return;
      event.preventDefault();
      this.pastedIds = nominations.map((item) => item.id).join('\n');
      this.pastedNames = nominations.map((item) => item.name).join('\n');
      this.clearReport();
    },

    /** Runs one long job with its button locked and, when it takes a while, a progress line. */
    async runJob(flag, job, fallbackMessage) {
      const startedAt = Date.now();
      this[flag] = true;
      try {
        await job((progress) => {
          if (Date.now() - startedAt >= PROGRESS_DELAY) this.progress = progress;
        });
      } catch (error) {
        if (!(error instanceof CancelledError)) this.showError(error.message || fallbackMessage);
      } finally {
        this[flag] = false;
        this.progress = null;
      }
    },

    async prepareFinalAttendance() {
      if (!this.canExtract) return;
      this.clearReport();
      await this.runJob(
        'loading',
        async (onProgress) => {
          const { report, fileName, message } = await this.client.extract(
            {
              files: [...this.attendanceFiles],
              nominations: {
                option: this.nominationOption,
                mode: this.nominationMode,
                file: this.nominationFile,
                ids: this.pastedIds,
                names: this.pastedNames,
              },
              minimumMinutes: this.minDurationStay,
            },
            onProgress
          );
          this.report = report;
          this.fileName = fileName;
          this.successMessage = message;
        },
        'The attendance could not be extracted. Check the uploaded files.'
      );
    },

    async exportExcel() {
      if (!this.report) return;
      await this.runJob(
        'exporting',
        async (onProgress) => {
          const url = URL.createObjectURL(await this.client.exportFile(onProgress));
          const link = document.createElement('a');
          link.href = url;
          link.download = this.fileName;
          link.click();
          setTimeout(() => URL.revokeObjectURL(url), 1000);
          this.successMessage = `Exported ${this.fileName}`;
        },
        'The Excel file could not be created. Extract the attendance again.'
      );
    },

    resetForm() {
      this.client.clear();
      Object.assign(this, emptyForm());
    },
  },
};
</script>

<style scoped>
.attendance-page {
  --primary: #273a8a;
  --primary-strong: #172554;
  --accent: #06b6d4;
  --success: #10b981;
  --warning: #f59e0b;
  --danger: #e11d48;
  --ink: #0f172a;
  --muted: #64748b;
  --line: rgba(148, 163, 184, 0.32);
  --glass: rgba(255, 255, 255, 0.74);
  --shadow: 0 22px 55px rgba(15, 23, 42, 0.12);
  min-height: 100vh;
  position: relative;
  overflow: hidden;
  padding: 42px 24px 54px;
  background: linear-gradient(120deg, #eef6ff, #f8fbff, #eef2ff, #ecfeff);
  background-size: 240% 240%;
  animation: gradientShift 16s ease infinite;
  color: var(--ink);
  font-family: Inter, ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
}

.background-grid {
  position: fixed;
  inset: 0;
  pointer-events: none;
  background-image:
    linear-gradient(rgba(39, 58, 138, 0.045) 1px, transparent 1px),
    linear-gradient(90deg, rgba(39, 58, 138, 0.045) 1px, transparent 1px),
    radial-gradient(circle at 20% 20%, rgba(6, 182, 212, 0.14), transparent 32%),
    radial-gradient(circle at 86% 8%, rgba(39, 58, 138, 0.12), transparent 28%);
  background-size: 48px 48px, 48px 48px, 100% 100%, 100% 100%;
}

.report-shell {
  position: relative;
  z-index: 1;
  max-width: 1240px;
  margin: 0 auto;
}

.hero-section {
  display: grid;
  grid-template-columns: minmax(0, 1fr) 330px;
  gap: 28px;
  align-items: center;
  margin-bottom: 22px;
}

.hero-copy h1 {
  margin: 12px 0 0;
  color: var(--primary-strong);
  font-size: clamp(34px, 5vw, 58px);
  font-weight: 900;
  line-height: 1.02;
  letter-spacing: 0;
}

.hero-copy p {
  max-width: 780px;
  margin: 16px 0 0;
  color: #475569;
  font-size: 17px;
  line-height: 1.65;
}

.hero-badge,
.status-pill {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  width: fit-content;
  padding: 8px 12px;
  border: 1px solid rgba(37, 99, 235, 0.18);
  border-radius: 999px;
  background: rgba(255, 255, 255, 0.68);
  color: var(--primary);
  font-size: 12px;
  font-weight: 850;
  text-transform: uppercase;
}

.hero-visual {
  display: grid;
  gap: 12px;
  padding: 18px;
  border: 1px solid rgba(255, 255, 255, 0.72);
  border-radius: 8px;
  background: linear-gradient(145deg, rgba(255,255,255,0.86), rgba(240,249,255,0.68));
  box-shadow: var(--shadow);
  transform: perspective(900px) rotateY(-8deg) rotateX(4deg);
  animation: floatCard 6s ease-in-out infinite;
}

.hero-card-row {
  display: grid;
  grid-template-columns: 42px 1fr;
  gap: 12px;
  align-items: center;
  padding: 12px;
  border: 1px solid rgba(148, 163, 184, 0.22);
  border-radius: 8px;
  background: rgba(255, 255, 255, 0.82);
}

.hero-card-row svg {
  color: var(--accent);
}

.hero-card-row strong,
.file-panel-header strong,
.file-chip strong,
.nomination-chip strong {
  display: block;
  color: var(--ink);
  font-size: 14px;
}

.hero-card-row span,
.file-panel-header span,
.file-chip span,
.nomination-chip span {
  display: block;
  margin-top: 2px;
  color: var(--muted);
  font-size: 12px;
}

.stepper-card,
.dashboard-card,
.command-card {
  margin-bottom: 18px;
  border: 1px solid rgba(255, 255, 255, 0.72);
  border-radius: 8px;
  background: var(--glass);
  box-shadow: var(--shadow);
  backdrop-filter: blur(18px);
}

.stepper-card {
  display: grid;
  grid-template-columns: repeat(4, minmax(0, 1fr));
  gap: 8px;
  padding: 12px;
}

.step-item {
  display: flex;
  min-height: 54px;
  align-items: center;
  gap: 10px;
  padding: 10px;
  border: 1px solid transparent;
  border-radius: 8px;
  color: var(--muted);
  font-size: 13px;
  font-weight: 800;
  transition: 180ms ease;
}

.step-icon {
  display: grid;
  width: 32px;
  height: 32px;
  place-items: center;
  border-radius: 8px;
  background: rgba(148, 163, 184, 0.14);
}

.step-item.active,
.step-item.complete {
  color: var(--primary-strong);
  border-color: rgba(37, 99, 235, 0.18);
  background: rgba(255, 255, 255, 0.66);
}

.step-item.active .step-icon,
.step-item.complete .step-icon {
  background: linear-gradient(135deg, var(--primary), var(--accent));
  color: #ffffff;
}

.notice {
  display: flex;
  align-items: center;
  gap: 10px;
  margin-bottom: 16px;
  padding: 13px 15px;
  border-left: 4px solid;
  border-radius: 8px;
  background: rgba(255, 255, 255, 0.86);
  box-shadow: 0 14px 30px rgba(15, 23, 42, 0.08);
  font-size: 14px;
  font-weight: 750;
}

.notice-error {
  border-color: var(--danger);
  color: #9f1239;
}

.notice-success {
  border-color: var(--success);
  color: #047857;
}

.dashboard-card {
  padding: 24px;
}

.section-heading {
  display: flex;
  justify-content: space-between;
  gap: 16px;
  margin-bottom: 18px;
}

.section-heading h2 {
  margin: 0;
  color: var(--ink);
  font-size: 20px;
  font-weight: 900;
}

.section-heading p {
  margin: 5px 0 0;
  color: var(--muted);
  font-size: 14px;
}

.drop-zone,
.excel-zone {
  grid-column: 1 / -1;
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  min-height: 138px;
  margin-top: 6px;
  padding: 20px;
  border: 1.5px dashed rgba(37, 99, 235, 0.35);
  border-radius: 8px;
  background: rgba(248, 250, 252, 0.72);
  color: #334155;
  text-align: center;
  cursor: pointer;
  transition: border-color 160ms ease, background 160ms ease;
}

.drop-zone:hover,
.excel-zone:hover {
  border-color: var(--accent);
  background: rgba(236, 254, 255, 0.62);
}

.drop-zone,
.excel-zone {
  position: relative;
}

/* Hidden on screen but still reachable with the keyboard. */
.drop-zone input,
.excel-zone input {
  position: absolute;
  width: 1px;
  height: 1px;
  overflow: hidden;
  opacity: 0;
}

.drop-zone:focus-within,
.excel-zone:focus-within {
  outline: 3px solid rgba(37, 99, 235, 0.45);
  outline-offset: 2px;
}

.drop-zone svg,
.excel-zone svg {
  color: var(--primary);
}

.drop-zone strong,
.excel-zone strong {
  color: var(--ink);
  font-size: 15px;
}

.drop-zone span,
.excel-zone span {
  margin-top: 4px;
  color: var(--muted);
  font-size: 13px;
}

.file-panel {
  margin-top: 18px;
  padding: 16px;
  border: 1px solid var(--line);
  border-radius: 8px;
  background: rgba(255, 255, 255, 0.62);
}

.file-panel-header {
  display: flex;
  justify-content: space-between;
  gap: 12px;
  margin-bottom: 12px;
}

.file-chip-grid {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 10px;
}

.file-chip,
.nomination-chip {
  display: grid;
  grid-template-columns: auto minmax(0, 1fr) auto;
  gap: 10px;
  align-items: center;
  padding: 10px;
  border: 1px solid var(--line);
  border-radius: 8px;
  background: rgba(255, 255, 255, 0.82);
}

.file-chip svg,
.nomination-chip svg {
  color: var(--primary);
}

.file-chip strong,
.nomination-chip strong {
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.file-chip button,
.nomination-chip button {
  display: grid;
  width: 30px;
  height: 30px;
  place-items: center;
  border: 0;
  border-radius: 8px;
  background: rgba(225, 29, 72, 0.08);
  color: var(--danger);
  cursor: pointer;
}

.options-grid {
  display: grid;
  grid-template-columns: minmax(240px, 0.8fr) minmax(340px, 1.2fr);
  gap: 20px;
  align-items: start;
}

.field-group,
.nomination-upload {
  display: flex;
  flex-direction: column;
  gap: 10px;
}

.nomination-upload {
  grid-column: 1 / -1;
}

.field-label {
  color: #334155;
  font-size: 13px;
  font-weight: 850;
}

.field-note {
  grid-column: 1 / -1;
  margin: 0;
  color: #475569;
  font-size: 13px;
}

.field-note.problem {
  color: #9f1239;
  font-weight: 700;
}

.paste-grid {
  display: grid;
  grid-template-columns: minmax(0, 0.8fr) minmax(0, 1.2fr);
  gap: 14px;
}

.paste-column {
  display: grid;
  gap: 8px;
}

.paste-column textarea {
  width: 100%;
  box-sizing: border-box;
  padding: 12px;
  border: 1px solid rgba(100, 116, 139, 0.55);
  border-radius: 8px;
  background: #ffffff;
  color: var(--ink);
  font: 14px/1.5 Calibri, ui-sans-serif, system-ui, sans-serif;
  white-space: pre;
  resize: vertical;
}

.paste-column textarea:focus-visible {
  border-color: var(--primary);
  outline: 2px solid rgba(37, 99, 235, 0.35);
}

.segmented,
.duration-pills {
  display: flex;
  flex-wrap: wrap;
  gap: 8px;
}

.segmented button,
.duration-pills button {
  display: inline-flex;
  min-height: 42px;
  align-items: center;
  gap: 7px;
  padding: 9px 14px;
  border: 1px solid var(--line);
  border-radius: 8px;
  background: rgba(255, 255, 255, 0.72);
  color: #475569;
  font-weight: 850;
  cursor: pointer;
  transition: 160ms ease;
}

.segmented button.selected,
.duration-pills button.selected {
  border-color: transparent;
  background: linear-gradient(135deg, var(--primary), var(--accent));
  color: #ffffff;
  box-shadow: 0 14px 28px rgba(37, 99, 235, 0.2);
}

.command-card {
  position: sticky;
  bottom: 14px;
  z-index: 2;
  padding: 16px;
}

.action-bar {
  display: flex;
  flex-wrap: wrap;
  gap: 12px;
}

.progress-line {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 8px 14px;
  margin-top: 12px;
  color: #475569;
  font-size: 13px;
  font-weight: 750;
}

.progress-line progress {
  flex: 1 1 200px;
  height: 8px;
  accent-color: #2563eb;
}

.btn {
  position: relative;
  display: inline-flex;
  min-height: 46px;
  align-items: center;
  justify-content: center;
  gap: 9px;
  overflow: hidden;
  padding: 11px 18px;
  border: 1px solid transparent;
  border-radius: 8px;
  font-size: 14px;
  font-weight: 900;
  cursor: pointer;
  transition: transform 160ms ease, box-shadow 160ms ease, opacity 160ms ease;
}

.btn::after {
  content: "";
  position: absolute;
  top: 0;
  left: -120%;
  width: 80%;
  height: 100%;
  background: linear-gradient(90deg, transparent, rgba(255,255,255,0.34), transparent);
  transform: skewX(-18deg);
  transition: left 420ms ease;
}

.btn:not(:disabled):hover {
  transform: translateY(-2px);
}

.btn:not(:disabled):hover::after {
  left: 140%;
}

.btn:disabled {
  opacity: 0.48;
  cursor: not-allowed;
}

.btn-primary {
  background: linear-gradient(135deg, #273a8a, #2563eb, #06b6d4);
  color: #ffffff;
  box-shadow: 0 16px 30px rgba(37, 99, 235, 0.26);
}

.btn-secondary {
  background: linear-gradient(135deg, #059669, #10b981);
  color: #ffffff;
  box-shadow: 0 16px 30px rgba(16, 185, 129, 0.2);
}

.btn-danger-ghost {
  border-color: rgba(225, 29, 72, 0.22);
  background: rgba(255, 247, 247, 0.78);
  color: #be123c;
}

.spinner {
  width: 16px;
  height: 16px;
  border: 2px solid rgba(255, 255, 255, 0.45);
  border-top-color: #ffffff;
  border-radius: 999px;
  animation: spin 800ms linear infinite;
}

.summary-grid {
  display: grid;
  grid-template-columns: repeat(5, minmax(0, 1fr));
  gap: 14px;
  margin-bottom: 18px;
}

.summary-card {
  min-height: 144px;
  padding: 18px;
  border: 1px solid rgba(255,255,255,0.72);
  border-radius: 8px;
  background: rgba(255, 255, 255, 0.78);
  box-shadow: 0 18px 38px rgba(15, 23, 42, 0.09);
  animation: riseIn 420ms ease both;
  animation-delay: var(--delay);
}

.summary-card svg {
  color: var(--primary);
}

.summary-card strong {
  display: block;
  margin-top: 14px;
  color: var(--ink);
  font-size: 34px;
  line-height: 1;
}

.summary-card span {
  display: block;
  margin-top: 8px;
  color: #334155;
  font-size: 13px;
  font-weight: 900;
}

.summary-card small {
  display: block;
  margin-top: 5px;
  color: var(--muted);
  font-size: 12px;
}

.preview-table-wrap {
  max-height: 320px;
  overflow: auto;
  border: 1px solid var(--line);
  border-radius: 8px;
}

.preview-table {
  width: 100%;
  border-collapse: collapse;
  background: rgba(255,255,255,0.76);
}

.preview-table th {
  position: sticky;
  top: 0;
  z-index: 1;
  padding: 12px;
  background: #0f172a;
  color: #ffffff;
  font-size: 12px;
  text-align: left;
}

.preview-table th,
.preview-table td {
  white-space: nowrap;
}

.preview-table td {
  padding: 12px;
  border-top: 1px solid rgba(148, 163, 184, 0.22);
  color: #334155;
  font-size: 13px;
}

.status-badge {
  display: inline-flex;
  padding: 5px 8px;
  border-radius: 999px;
  font-weight: 850;
}

.status-badge.present {
  background: rgba(16, 185, 129, 0.12);
  color: #047857;
}

.status-badge.absent {
  background: rgba(225, 29, 72, 0.1);
  color: #be123c;
}

.empty-state {
  display: grid;
  min-height: 170px;
  place-items: center;
  padding: 26px;
  border: 1px dashed var(--line);
  border-radius: 8px;
  background: rgba(255, 255, 255, 0.54);
  color: var(--muted);
  text-align: center;
}

.empty-state svg {
  color: var(--primary);
}

.empty-state strong {
  margin-top: 10px;
  color: var(--ink);
}

@keyframes gradientShift {
  0%, 100% { background-position: 0% 50%; }
  50% { background-position: 100% 50%; }
}

@keyframes floatCard {
  0%, 100% { transform: perspective(900px) rotateY(-8deg) rotateX(4deg) translateY(0); }
  50% { transform: perspective(900px) rotateY(-5deg) rotateX(5deg) translateY(-8px); }
}

@keyframes riseIn {
  from { opacity: 0; transform: translateY(14px); }
  to { opacity: 1; transform: translateY(0); }
}

@keyframes spin {
  to { transform: rotate(360deg); }
}

@media (max-width: 1080px) {
  .hero-section,
  .options-grid,
  .summary-grid {
    grid-template-columns: 1fr;
  }

  .hero-visual {
    max-width: 420px;
    transform: none;
  }

  .stepper-card {
    grid-template-columns: repeat(2, minmax(0, 1fr));
  }
}

@media (max-width: 720px) {
  .attendance-page {
    padding: 24px 14px 34px;
  }

  .hero-copy h1 {
    font-size: 34px;
  }

  .dashboard-card,
  .command-card {
    padding: 16px;
  }

  .file-chip-grid,
  .paste-grid,
  .stepper-card {
    grid-template-columns: 1fr;
  }

  .section-heading,
  .file-panel-header {
    flex-direction: column;
  }

  .action-bar,
  .btn {
    width: 100%;
  }

  .command-card {
    position: static;
  }
}
</style>
