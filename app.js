(() => {
  const fileInput = document.getElementById("file-input");
  const importCodeInput = document.getElementById("import-code");
  const importCodeBtn = document.getElementById("import-code-btn");
  const datasetBox = document.getElementById("dataset-box");
  const mainTabs = Array.from(document.querySelectorAll(".main-tab"));
  const analysisSection = document.getElementById("analysis-section");
  const generatorSection = document.getElementById("generator-section");
  const twFormTitle = document.getElementById("tw-form-title");
  const twFormLimit = document.getElementById("tw-form-limit");
  const twFormPlayers = document.getElementById("tw-form-players");
  const twFormQuestions = document.getElementById("tw-form-questions");
  const twQuestionSetSelect = document.getElementById("tw-question-set-select");
  const twQuestionSetLoad = document.getElementById("tw-question-set-load");
  const twQuestionFileInput = document.getElementById("tw-question-file-input");
  const twQuestionSetStatus = document.getElementById("tw-question-set-status");
  const twFormCategories = document.getElementById("tw-form-categories");
  const twFormConvert = document.getElementById("tw-form-convert");
  const twFormCopy = document.getElementById("tw-form-copy");
  const twFormDownload = document.getElementById("tw-form-download");
  const twFormDownloadQuestions = document.getElementById("tw-form-download-questions");
  const twFormOutput = document.getElementById("tw-form-output");
  const twFormPreview = document.getElementById("tw-form-preview");
  const datasetSelect = document.getElementById("dataset-select");
  const datasetManager = document.getElementById("dataset-manager");
  const compareRow = document.getElementById("compare-row");
  const compareNote = document.getElementById("compare-note");
  const compareSelectA = document.getElementById("compare-a");
  const compareSelectB = document.getElementById("compare-b");
  const statusEl = document.getElementById("status");
  const summaryEl = document.getElementById("summary");
  const viewsEl = document.getElementById("views");
  const viewContainer = document.getElementById("view-container");
  const exportLinkBtn = document.getElementById("export-link-btn");
  const exportCsvBtn = document.getElementById("export-csv-btn");
  const exportHtmlBtn = document.getElementById("export-html-btn");
  const exportBox = document.getElementById("export-box");
  const exportLinkInput = document.getElementById("export-link");
  const copyLinkBtn = document.getElementById("copy-link-btn");
  const tabs = Array.from(document.querySelectorAll(".tab"));

  const CATEGORY_MAP = new Map([
    ["Immagina di andare in trasferta. Chi vorresti in camera con te? (Seleziona 3)", "Sociali"],
    ["Immagina di andare in trasferta. Chi non vorresti in camera con te? (Seleziona 3)", "Sociali"],
    ["Chi preferiresti che l'allenatore avesse scelto come capitano della squadra? (Seleziona 3)", "Attitudinali"],
    ["Chi non sarebbe adatta a fare il capitano? (Seleziona 3)", "Attitudinali"],
    ["Immagina di giocare una partita decisiva. Chi vorresti con te in campo? (Seleziona 3)", "Tecniche"],
    ["Chi non vorresti con te in campo in una partita decisiva? (Seleziona 3)", "Tecniche"],
    ["Sei al tie-break (set dello spareggio). Chi secondo te dovrebbe giocare? (Seleziona 3)", "Tecniche"],
    ["Chi non dovrebbe giocare al tie-break? (Seleziona 3)", "Tecniche"],
    ["Durante l'allenamento, in un esercizio a coppie, chi vorresti con te? (Seleziona 3)", "Attitudinali"],
    ["Durante l'allenamento, chi non vorresti come compagna in un esercizio a coppie? (Seleziona 3)", "Attitudinali"],
    ["Durante l'allenamento, chi secondo te dà sempre il massimo? (Seleziona 3)", "Attitudinali"],
    ["Chi secondo te non dà sempre il massimo durante l'allenamento? (Seleziona 3)", "Attitudinali"],
    ["In un momento decisivo della partita, chi vorresti andasse a battere? (Seleziona 3)", "Tecniche"],
    ["In un momento decisivo, chi preferiresti non mandare a battere? (Seleziona 3)", "Tecniche"],
    ["Sei l'alzatore, sul 24-23 per la tua squadra. A chi alzi il pallone? (Seleziona 3)", "Tecniche"],
    ["Chi non vorresti che attaccasse sul 24-23? (Seleziona 3)", "Tecniche"],
    ["Se una sera sei sola, con chi ti piacerebbe uscire? (Seleziona 3)", "Sociali"],
    ["Con chi non ti andrebbe di uscire una sera? (Seleziona 3)", "Sociali"],
    ["Devi creare una squadra forte per vincere con altre 3 persone. Chi scegli? (Seleziona 3)", "Tecniche"],
    ["Chi non sceglieresti per creare una squadra forte? (Seleziona 3)", "Tecniche"],
    ["Chi tra le tue compagne può dare il maggior contributo in un momento critico della partita? (Seleziona 3)", "Attitudinali"],
    ["Chi non pensi possa contribuire in un momento critico della partita? (Seleziona 3)", "Attitudinali"],
    ["Hai un problema e vuoi confrontarti con delle compagne di squadra. Con chi ne parli? (Seleziona 3)", "Sociali"],
    ["Con chi non ti confronteresti per parlare di un problema? (Seleziona 3)", "Sociali"],
    ["La squadra ha dei problemi. Chi potrebbe farsi portavoce presso l’allenatore o i dirigenti? (Seleziona 3)", "Attitudinali"],
    ["Chi non sarebbe adatta a farsi portavoce della squadra? (Seleziona 3)", "Attitudinali"],
    ["Chi sono secondo te le più forti della squadra? (Seleziona 3)", "Tecniche"],
    ["Chi sono secondo te le più scarse della squadra? (Seleziona 3)", "Tecniche"],
    ["Chi sono le compagne più simpatiche? (Seleziona 3)", "Sociali"],
    ["Chi sono le compagne più antipatiche? (Seleziona 3)", "Sociali"]
  ]);

  const CATEGORIES = ["Tecniche", "Attitudinali", "Sociali"];
  const CATEGORY_MAP_NORMALIZED = new Map(
    Array.from(CATEGORY_MAP.entries()).map(([question, category]) => [
      normalizeQuestion(question),
      category
    ])
  );

  const playerSelections = new WeakMap();
  let playerCompareMode = "datasets";
  let playerCompareDatasetId = null;
  let playerCompareName = null;
  let playerCompareNames = [];
  const renderers = new Map();
  const datasets = [];
  let currentAnalysis = null;
  let currentDatasetId = null;
  let datasetCounter = 1;
  let visibleDatasetIds = new Set();
  let hasVisibleState = false;
  let latestTeamweaveScript = "";
  let isRestoringDatasets = false;
  const DATASETS_KEY = "teamweave:datasets";
  const DATASET_STATE_KEY = "teamweave:datasetState";
  const QUESTION_SET_CHOICE_KEY = "teamweave:generatorQuestionSet";
  const VIEW_KEY = "teamweave:lastView";
  const LINK_PARAM = "data";
  const QUESTION_SETS_DIR = "question-sets/";
  const DEFAULT_QUESTION_SETS = [
    { name: "Set Domande 1", url: "question-sets/Set%20Domande%201.txt" }
  ];
  const PALETTE = {
    posMatrix: ["#ffffff", "#00a933"],
    posTotals: ["#ffffff", "#81d41a"],
    negMatrix: ["#ffffff", "#ff0000"],
    negTotals: ["#ffffff", "#800080"],
    nonRic: ["#ffffff", "#ff8000"],
    network: ["#d73027", "#fee08b", "#1a9850"]
  };
  const IS_EXPORT_MODE = Boolean(window.TEAMWEAVE_EXPORT_MODE);
  const EXPORT_ORDER = Array.isArray(window.TEAMWEAVE_EXPORT_ORDER)
    ? window.TEAMWEAVE_EXPORT_ORDER.slice()
    : null;
  const INLINE_STYLES = ":root {\n  color-scheme: light;\n  --bg: #f5f1e8;\n  --bg-2: #f0e5d2;\n  --ink: #1c201a;\n  --muted: #4b4f44;\n  --accent: #b65a2a;\n  --accent-2: #2d6a4f;\n  --card: #ffffff;\n  --border: rgba(28, 32, 26, 0.12);\n  --shadow: 0 18px 40px rgba(27, 29, 25, 0.14);\n}\n\n* {\n  box-sizing: border-box;\n}\n\nbody {\n  margin: 0;\n  font-family: \"Palatino Linotype\", \"Book Antiqua\", Palatino, \"Georgia\", serif;\n  color: var(--ink);\n  background: radial-gradient(circle at top left, #fffaf0 0%, var(--bg) 60%, var(--bg-2) 100%);\n  min-height: 100vh;\n}\n\n.main-tabs {\n  display: flex;\n  gap: 0.6rem;\n  flex-wrap: wrap;\n  margin: 0 0 1.2rem;\n}\n\n.main-tab {\n  border: 1px solid var(--border);\n  background: rgba(255, 255, 255, 0.8);\n  color: var(--ink);\n  padding: 0.65rem 1.1rem;\n  border-radius: 999px;\n  font-weight: 600;\n  cursor: pointer;\n}\n\n.main-tab.active {\n  background: var(--accent);\n  color: #fff7f0;\n  border-color: transparent;\n}\n\n.bg-shapes {\n  position: fixed;\n  inset: 0;\n  background:\n    radial-gradient(circle at 10% 20%, rgba(182, 90, 42, 0.18), transparent 45%),\n    radial-gradient(circle at 90% 15%, rgba(45, 106, 79, 0.16), transparent 40%),\n    radial-gradient(circle at 20% 90%, rgba(27, 111, 192, 0.12), transparent 50%);\n  pointer-events: none;\n  z-index: 0;\n}\n\n.hero {\n  position: relative;\n  display: flex;\n  justify-content: space-between;\n  align-items: flex-end;\n  gap: 2rem;\n  padding: 3rem clamp(1.5rem, 4vw, 4rem) 2rem;\n  z-index: 1;\n}\n\n.hero-content h1 {\n  margin: 0 0 0.5rem;\n  font-size: clamp(2.4rem, 4vw, 4rem);\n  letter-spacing: -0.02em;\n}\n\n.eyebrow {\n  text-transform: uppercase;\n  letter-spacing: 0.2em;\n  font-size: 0.8rem;\n  margin: 0 0 0.5rem;\n  color: var(--accent-2);\n}\n\n.subtitle {\n  margin: 0;\n  max-width: 32rem;\n  color: var(--muted);\n  font-size: 1.05rem;\n}\n\n.hero-badge {\n  background: linear-gradient(160deg, #183c2f, #2d6a4f);\n  color: #fdfcf8;\n  padding: 1.2rem 1.6rem;\n  border-radius: 1.2rem;\n  box-shadow: var(--shadow);\n  font-family: \"Trebuchet MS\", \"Gill Sans\", \"Segoe UI\", sans-serif;\n}\n\n.hero-badge span {\n  display: block;\n  text-transform: uppercase;\n  letter-spacing: 0.2em;\n  font-size: 0.7rem;\n  opacity: 0.8;\n}\n\n.hero-badge strong {\n  font-size: 1.1rem;\n}\n\n.main {\n  position: relative;\n  z-index: 1;\n  padding: 0 clamp(1.5rem, 4vw, 4rem) 4rem;\n}\n\n.panel {\n  background: var(--card);\n  padding: 1.8rem;\n  border-radius: 1.2rem;\n  box-shadow: var(--shadow);\n  border: 1px solid var(--border);\n  margin-bottom: 2rem;\n}\n\n.upload-row {\n  display: flex;\n  flex-wrap: wrap;\n  gap: 1rem;\n  margin-top: 1rem;\n}\n\n.export-box {\n  margin-top: 1.2rem;\n  display: grid;\n  gap: 0.6rem;\n}\n\n.export-box label {\n  font-weight: 600;\n}\n\n.export-row {\n  display: flex;\n  gap: 0.6rem;\n  flex-wrap: wrap;\n}\n\n.export-row input {\n  flex: 1 1 260px;\n  padding: 0.6rem 0.8rem;\n  border-radius: 0.6rem;\n  border: 1px solid var(--border);\n  background: #fdfcf8;\n}\n\n.import-box {\n  margin-top: 1.2rem;\n  display: grid;\n  gap: 0.6rem;\n}\n\n.import-box label {\n  font-weight: 600;\n}\n\n#import-code {\n  width: 100%;\n  min-height: 110px;\n  padding: 0.8rem;\n  border-radius: 0.8rem;\n  border: 1px solid var(--border);\n  background: #fdfcf8;\n  font-family: \"Trebuchet MS\", \"Gill Sans\", \"Segoe UI\", sans-serif;\n  resize: vertical;\n}\n\n#tw-form-output {\n  white-space: pre-wrap;\n}\n\n.tw-form-box {\n  margin-top: 1.2rem;\n  display: grid;\n  gap: 0.6rem;\n  padding: 1rem;\n  border-radius: 1rem;\n  border: 1px solid var(--border);\n  background: #fffefb;\n}\n\n.tw-categories {\n  display: grid;\n  gap: 0.4rem;\n  margin-top: 0.6rem;\n}\n\n.tw-category-list {\n  display: grid;\n  gap: 0.6rem;\n}\n\n.tw-category-row {\n  display: grid;\n  grid-template-columns: minmax(140px, 1fr) 2fr;\n  gap: 0.6rem;\n  align-items: center;\n  padding: 0.6rem 0.8rem;\n  border-radius: 0.8rem;\n  border: 1px solid rgba(28, 32, 26, 0.08);\n  background: #f9f4ea;\n}\n\n.tw-category-label {\n  font-weight: 600;\n}\n\n.tw-category-sep {\n  color: var(--muted);\n  font-weight: 400;\n  margin: 0 0.35rem;\n}\n\n.tw-category-options {\n  display: flex;\n  gap: 0.8rem;\n  flex-wrap: wrap;\n}\n\n.tw-category-option {\n  display: inline-flex;\n  align-items: center;\n  gap: 0.4rem;\n  font-family: \"Trebuchet MS\", \"Gill Sans\", \"Segoe UI\", sans-serif;\n}\n\n.tw-category-option input {\n  width: 1rem;\n  height: 1rem;\n}\n\n.tw-form-box h3 {\n  margin: 0;\n}\n\n.form-grid {\n  display: grid;\n  grid-template-columns: minmax(160px, 1fr) minmax(220px, 2fr);\n  gap: 0.6rem 1rem;\n  align-items: center;\n}\n\n.form-grid input,\n.form-grid select {\n  padding: 0.6rem 0.8rem;\n  border-radius: 0.6rem;\n  border: 1px solid var(--border);\n  background: #fdfcf8;\n  font-family: \"Trebuchet MS\", \"Gill Sans\", \"Segoe UI\", sans-serif;\n}\n\n.tall {\n  min-height: 140px;\n  padding: 0.8rem;\n  border-radius: 0.8rem;\n  border: 1px solid var(--border);\n  background: #fdfcf8;\n  font-family: \"Trebuchet MS\", \"Gill Sans\", \"Segoe UI\", sans-serif;\n  resize: vertical;\n}\n\n.result.pre {\n  border-radius: 0.8rem;\n  border: 1px solid var(--border);\n  background: #f1e7d2;\n  padding: 0.8rem;\n  font-family: \"Trebuchet MS\", \"Gill Sans\", \"Segoe UI\", sans-serif;\n  white-space: pre-wrap;\n}\n\n.parsed .question {\n  padding: 0.4rem 0.6rem;\n  border-radius: 0.6rem;\n  border: 1px solid rgba(28, 32, 26, 0.08);\n  background: #fffefb;\n  margin-bottom: 0.4rem;\n}\n\n.dataset-box {\n  margin-top: 1.2rem;\n  display: grid;\n  gap: 0.8rem;\n}\n\n.dataset-row {\n  display: grid;\n  gap: 0.4rem;\n}\n\n.dataset-row label {\n  font-weight: 600;\n}\n\n.dataset-row select {\n  padding: 0.6rem 0.8rem;\n  border-radius: 0.6rem;\n  border: 1px solid var(--border);\n  background: #fdfcf8;\n  font-family: \"Trebuchet MS\", \"Gill Sans\", \"Segoe UI\", sans-serif;\n}\n\n.dataset-manager {\n  display: grid;\n  gap: 0.6rem;\n}\n\n.dataset-manager-grid {\n  display: grid;\n  gap: 0.6rem;\n}\n\n.dataset-manager-item {\n  display: grid;\n  grid-template-columns: minmax(0, 1fr) auto auto;\n  gap: 0.6rem 1rem;\n  align-items: center;\n  padding: 0.5rem 0.7rem;\n  border-radius: 0.8rem;\n  border: 1px solid var(--border);\n  background: #fffefb;\n}\n\n.dataset-manager-toggle {\n  display: flex;\n  align-items: center;\n  gap: 0.6rem;\n  font-family: \"Trebuchet MS\", \"Gill Sans\", \"Segoe UI\", sans-serif;\n}\n\n.dataset-manager-toggle input {\n  width: 1rem;\n  height: 1rem;\n}\n\n.dataset-manager-order {\n  display: flex;\n  align-items: center;\n  gap: 0.8rem;\n  font-family: \"Trebuchet MS\", \"Gill Sans\", \"Segoe UI\", sans-serif;\n  font-size: 0.9rem;\n}\n\n.dataset-manager-order label {\n  display: inline-flex;\n  align-items: center;\n  gap: 0.35rem;\n}\n\n.dataset-manager-order input {\n  width: 1rem;\n  height: 1rem;\n}\n\n.dataset-remove {\n  display: inline-flex;\n  align-items: center;\n  justify-content: center;\n  width: 2.5rem;\n  height: 2.5rem;\n  padding: 0.5rem;\n  border: 1px solid var(--border);\n  border-radius: 0.6rem;\n  background: transparent;\n  color: #9b2c2c;\n}\n\n.dataset-remove svg {\n  width: 1.25rem;\n  height: 1.25rem;\n}\n\n.dataset-remove:hover {\n  background: #fde3e3;\n}\n\n.dataset-picker {\n  display: grid;\n  gap: 0.6rem;\n  margin-top: 0.8rem;\n}\n\n.dataset-option {\n  display: flex;\n  align-items: center;\n  gap: 0.6rem;\n  font-family: \"Trebuchet MS\", \"Gill Sans\", \"Segoe UI\", sans-serif;\n}\n\n.dataset-option input {\n  width: 1rem;\n  height: 1rem;\n}\n\n.compare-selects {\n  display: grid;\n  grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));\n  gap: 0.6rem;\n}\n\ninput[type=\"file\"] {\n  flex: 1 1 250px;\n  padding: 0.6rem;\n  border-radius: 0.6rem;\n  border: 1px dashed var(--border);\n  background: #fdfcf8;\n}\n\nbutton {\n  border: none;\n  padding: 0.75rem 1.2rem;\n  border-radius: 999px;\n  background: var(--accent);\n  color: #fff7f0;\n  cursor: pointer;\n  font-weight: 600;\n  transition: transform 0.2s ease, box-shadow 0.2s ease;\n}\n\nbutton:hover {\n  transform: translateY(-1px);\n  box-shadow: 0 10px 16px rgba(182, 90, 42, 0.25);\n}\n\n.status {\n  margin-top: 1rem;\n  color: var(--muted);\n  font-size: 0.95rem;\n}\n\n.status.error {\n  color: #9b2c2c;\n}\n\n.summary {\n  display: grid;\n  grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));\n  gap: 1rem;\n  margin-bottom: 2rem;\n}\n\n.summary-card {\n  background: rgba(255, 255, 255, 0.9);\n  border-radius: 1rem;\n  padding: 1rem 1.4rem;\n  border: 1px solid var(--border);\n  display: flex;\n  flex-direction: column;\n  gap: 0.4rem;\n}\n\n.summary-card-pos {\n  background: #e4f5e6;\n  border-color: rgba(45, 106, 79, 0.3);\n}\n\n.summary-card-neg {\n  background: #fde3e3;\n  border-color: rgba(215, 48, 39, 0.3);\n}\n\n.summary-card strong {\n  font-size: 1.6rem;\n}\n\n.tabs {\n  display: flex;\n  flex-wrap: wrap;\n  gap: 0.6rem;\n  margin-bottom: 1.5rem;\n}\n\n.tab {\n  background: rgba(255, 255, 255, 0.8);\n  color: var(--ink);\n  border: 1px solid var(--border);\n}\n\n.tab.active {\n  background: var(--accent-2);\n  color: #fdfcf8;\n  border-color: transparent;\n}\n\n.view-container {\n  background: var(--card);\n  border-radius: 1.2rem;\n  padding: 1.4rem;\n  border: 1px solid var(--border);\n  box-shadow: var(--shadow);\n}\n\n.dual-view {\n  background: transparent;\n  border: none;\n  box-shadow: none;\n  padding: 0;\n  display: grid;\n  grid-template-columns: repeat(auto-fit, minmax(320px, 1fr));\n  gap: 1rem;\n}\n\n.view-panel {\n  background: var(--card);\n  border-radius: 1.2rem;\n  padding: 1.4rem;\n  border: 1px solid var(--border);\n  box-shadow: var(--shadow);\n}\n\n.table-wrap {\n  overflow: auto;\n  max-height: 70vh;\n  border-radius: 0.8rem;\n  border: 1px solid var(--border);\n}\n\n.classification-wrap {\n  max-height: none;\n}\n\n.matrix-table td.classification-label {\n  white-space: nowrap;\n  text-align: left;\n  padding-right: 0.5rem;\n}\n\n.matrix-table {\n  width: max-content;\n  border-collapse: collapse;\n  font-family: \"Trebuchet MS\", \"Gill Sans\", \"Segoe UI\", sans-serif;\n  font-size: 0.85rem;\n}\n\n.matrix-table th,\n.matrix-table td {\n  border: 1px solid rgba(28, 32, 26, 0.08);\n  padding: 0.35rem 0.5rem;\n  text-align: center;\n  min-width: 2.4rem;\n  background: #fffefb;\n}\n\n.matrix-table td {\n  position: relative;\n  padding-right: 1.3rem;\n  line-height: 1.1;\n}\n\n@media (hover: hover) {\n  table tr:hover > th,\n  table tr:hover > td {\n    box-shadow:\n      inset 0 2px 0 rgba(38, 68, 64, 0.7),\n      inset 0 -2px 0 rgba(38, 68, 64, 0.7),\n      inset 0 0 0 9999px rgba(38, 68, 64, 0.1);\n  }\n}\n\n.diff-arrow {\n  position: absolute;\n  right: 0.3rem;\n  top: 50%;\n  transform: translateY(-50%);\n  font-weight: 800;\n  font-size: 1.05rem;\n  line-height: 1;\n}\n\n.diff-up {\n  color: #1a9850;\n}\n\n.diff-down {\n  color: #d73027;\n}\n\n.matrix-table td.delta-good {\n  background-color: rgba(129, 212, 26, 0.35) !important;\n}\n\n.matrix-table td.delta-bad {\n  background-color: rgba(215, 48, 39, 0.35) !important;\n}\n\n.matrix-table thead th {\n  position: sticky;\n  top: 0;\n  background: #f7f1e4;\n  z-index: 2;\n}\n\n.classification-wrap thead th:nth-child(2),\n.classification-wrap thead th:nth-child(3) {\n  background: #344b49;\n  color: #fffefb;\n  border-top: 3px solid #8fb8a8;\n}\n\n.classification-wrap tbody td:nth-child(2),\n.classification-wrap tbody td:nth-child(3) {\n  font-weight: 800;\n}\n\n.classification-wrap tr > :nth-child(2) {\n  border-left: 2px solid #637d77;\n}\n\n.classification-wrap tr > :nth-child(3) {\n  border-right: 3px solid #637d77;\n}\n\n.matrix-table tbody th {\n  position: sticky;\n  left: 0;\n  background: #f7f1e4;\n  text-align: left;\n  z-index: 1;\n}\n\n.matrix-table thead .sticky-right {\n  position: sticky;\n  right: 0;\n  background: #f7f1e4;\n  z-index: 3;\n}\n\n.matrix-table tbody .sticky-right {\n  position: sticky;\n  right: 0;\n  background: #fffefb;\n  z-index: 1;\n}\n\n.matrix-table tfoot .sticky-right {\n  position: sticky;\n  right: 0;\n  background: #f1e7d2;\n  z-index: 2;\n}\n\n.matrix-table tfoot th,\n.matrix-table tfoot td {\n  background: #f1e7d2;\n  font-weight: 600;\n}\n\n.note {\n  color: var(--muted);\n  margin-bottom: 1rem;\n}\n\n.note.error {\n  color: #9b2c2c;\n}\n\n.responses-list {\n  display: grid;\n  gap: 1rem;\n}\n\n.response-card {\n  border-radius: 1rem;\n  border: 1px solid var(--border);\n  background: #fffefb;\n  padding: 0.8rem 1rem;\n}\n\n.response-card summary {\n  cursor: pointer;\n  list-style: none;\n  font-weight: 600;\n  display: flex;\n  justify-content: space-between;\n  align-items: center;\n  gap: 1rem;\n}\n\n.response-card summary::-webkit-details-marker {\n  display: none;\n}\n\n.response-meta {\n  display: flex;\n  gap: 0.6rem;\n  font-size: 0.85rem;\n  color: var(--muted);\n}\n\n.response-grid {\n  display: grid;\n  gap: 0.8rem;\n  margin-top: 0.8rem;\n}\n\n.response-group {\n  border-left: 3px solid var(--border);\n  padding-left: 0.8rem;\n}\n\n.response-group h4 {\n  margin: 0 0 0.4rem;\n}\n\n.response-group ul {\n  margin: 0;\n  padding-left: 1rem;\n}\n\n.response-items {\n  display: grid;\n  gap: 0.5rem;\n}\n\n.response-item {\n  display: grid;\n  grid-template-columns: minmax(180px, 1.2fr) minmax(200px, 1fr);\n  gap: 0.8rem;\n  align-items: start;\n  padding: 0.5rem 0.6rem;\n  border-radius: 0.6rem;\n  background: #f9f4ea;\n}\n\n.response-item.positive {\n  background: #e4f5e6;\n}\n\n.response-item.negative {\n  background: #fde3e3;\n}\n\n.response-question {\n  font-weight: 600;\n}\n\n.response-answer {\n  color: var(--muted);\n}\n\n.response-answer.empty {\n  color: #9b8f7a;\n  font-style: italic;\n}\n\n.response-pill {\n  display: inline-block;\n  padding: 0.2rem 0.6rem;\n  border-radius: 999px;\n  font-size: 0.75rem;\n  background: #f1e7d2;\n  margin-left: 0.4rem;\n}\n\n.top-questions-controls {\n  display: flex;\n  gap: 1rem;\n  flex-wrap: wrap;\n  align-items: center;\n  margin-bottom: 1rem;\n}\n\n.top-questions-controls label {\n  display: inline-flex;\n  align-items: center;\n  gap: 0.6rem;\n  font-weight: 600;\n}\n\n.top-questions-controls input {\n  width: 4.5rem;\n  padding: 0.35rem 0.5rem;\n  border-radius: 0.5rem;\n  border: 1px solid var(--border);\n  background: #fdfcf8;\n  font-family: \"Trebuchet MS\", \"Gill Sans\", \"Segoe UI\", sans-serif;\n}\n\n.top-questions-list {\n  display: grid;\n  gap: 1rem;\n}\n\n.top-questions-card h3 {\n  margin: 0 0 0.6rem;\n}\n\n.top-questions-grid {\n  display: grid;\n  grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));\n  gap: 1rem;\n}\n\n.top-questions-column h4 {\n  margin: 0 0 0.5rem;\n}\n\n.top-questions-items {\n  margin: 0;\n  padding-left: 1.2rem;\n  display: grid;\n  gap: 0.4rem;\n}\n\n.top-questions-item {\n  display: flex;\n  justify-content: space-between;\n  gap: 0.6rem;\n  align-items: baseline;\n  padding: 0.35rem 0.5rem;\n  border-radius: 0.5rem;\n}\n\n.top-questions-positive .top-questions-item {\n  background: #e4f5e6;\n}\n\n.top-questions-negative .top-questions-item {\n  background: #fde3e3;\n}\n\n.top-questions-count {\n  font-weight: 700;\n  background: #f1e7d2;\n  border-radius: 999px;\n  padding: 0.1rem 0.5rem;\n  white-space: nowrap;\n}\n\n.network {\n  display: grid;\n  grid-template-columns: 1fr;\n  gap: 1.6rem;\n}\n\n.network-legend {\n  display: grid;\n  gap: 0.4rem;\n  margin-bottom: 1rem;\n  font-size: 0.85rem;\n  color: var(--muted);\n}\n\n.legend-row {\n  display: grid;\n  grid-template-columns: auto 1fr auto;\n  align-items: center;\n  gap: 0.6rem;\n}\n\n.legend-bar {\n  height: 8px;\n  border-radius: 999px;\n  border: 1px solid var(--border);\n}\n\n.legend-range {\n  font-size: 0.8rem;\n}\n\n.network canvas {\n  width: 100%;\n  height: clamp(320px, 45vw, 520px);\n  display: block;\n  border-radius: 1rem;\n  border: 1px solid var(--border);\n  background: #fffefb;\n}\n\n.network-list {\n  background: #fffefb;\n  border-radius: 1rem;\n  border: 1px solid var(--border);\n  padding: 1rem;\n  height: 520px;\n  overflow: auto;\n}\n\n.network-list h3 {\n  margin-top: 0;\n}\n\n.hidden {\n  display: none;\n}\n\n.footer {\n  padding: 2rem clamp(1.5rem, 4vw, 4rem);\n  text-align: center;\n  color: var(--muted);\n}\n\n@media (max-width: 900px) {\n  .hero {\n    flex-direction: column;\n    align-items: flex-start;\n  }\n\n  .hero-badge {\n    align-self: stretch;\n  }\n\n  .network {\n    grid-template-columns: 1fr;\n  }\n\n  .network-list {\n    height: 420px;\n  }\n}\n\n@media (max-width: 600px) {\n  .form-grid {\n    grid-template-columns: 1fr;\n  }\n\n  .tw-category-row {\n    grid-template-columns: 1fr;\n  }\n\n  .matrix-table {\n    font-size: 0.75rem;\n  }\n\n  button {\n    width: 100%;\n  }\n}\n\n.player-control {\n  display: flex;\n  flex-wrap: wrap;\n  align-items: center;\n  gap: 0.75rem;\n  margin: 1rem 0;\n  font-weight: 700;\n}\n\n.player-control select {\n  width: auto;\n  max-width: 100%;\n}\n\n.player-labels {\n  color: #344b49;\n  font-weight: 700;\n  line-height: 1.6;\n}\n\n.player-stats {\n  display: grid;\n  grid-template-columns: repeat(auto-fit, minmax(145px, 1fr));\n  gap: 0.75rem;\n}\n\n.player-stats > div {\n  display: flex;\n  flex-direction: column;\n  justify-content: space-between;\n  gap: 0.5rem;\n  padding: 1rem;\n  border: 1px solid var(--border);\n  border-radius: 0.8rem;\n  background: #fffefb;\n}\n\n.player-stats strong {\n  font-size: 1.6rem;\n  color: #344b49;\n}\n\n.player-delta {\n  display: inline-block;\n  margin-left: 0.4rem;\n  font-family: \"Trebuchet MS\", \"Gill Sans\", \"Segoe UI\", sans-serif;\n  font-size: 0.8rem;\n  font-weight: 800;\n  white-space: nowrap;\n}\n\n.player-delta-good { color: #176d3c; }\n.player-delta-bad { color: #ad2822; }\n.player-stats .player-delta { margin-left: 0; }\n\n.player-section h3 {\n  margin-top: 1.5rem;\n}\n\n.player-table-wrap {\n  max-height: none;\n}\n\n.player-table-wrap th,\n.player-table-wrap td {\n  max-width: 28rem;\n  white-space: normal;\n  overflow-wrap: anywhere;\n}\n\n.player-chart {\n  padding: 1rem;\n  margin: 1rem 0;\n  border: 1px solid var(--border);\n  border-radius: 0.8rem;\n  background: #fffefb;\n}\n\n.player-bar-group {\n  margin: 1rem 0;\n}\n\n.player-bar-line {\n  display: grid;\n  grid-template-columns: 5rem minmax(0, 1fr) minmax(3rem, auto);\n  gap: 0.5rem;\n  align-items: center;\n  margin-top: 0.4rem;\n  font-size: 0.85rem;\n}\n\n.player-bar-track {\n  background: #f0eee7;\n  height: 0.75rem;\n  border-radius: 0.25rem;\n  overflow: hidden;\n}\n\n.player-bar {\n  height: 100%;\n}\n\n.player-bar.positive {\n  background: #39816a;\n}\n\n.player-bar.negative {\n  background: #bc564a;\n}\n\n.player-network {\n  overflow-x: auto;\n  margin-bottom: 1rem;\n}\n\n.player-network svg {\n  display: block;\n  width: 100%;\n  min-width: 640px;\n}\n\n.captain-controls {\n  display: flex;\n  flex-wrap: wrap;\n  align-items: center;\n  gap: 0.75rem 1.5rem;\n}\n\n.captain-controls .player-control {\n  flex-direction: column;\n  align-items: flex-start;\n}\n\n.captain-recommendation {\n  padding: 1rem;\n  background: #e4eee8;\n  border-left: 4px solid #39816a;\n  font-weight: 700;\n}\n\n.captain-coverage {\n  display: flex;\n  min-height: 2rem;\n  gap: 3px;\n  margin: 1rem 0;\n}\n\n.captain-coverage > div {\n  flex-basis: 0;\n  text-align: center;\n  padding: 0.5rem 0;\n  font-weight: 700;\n  border-bottom: 4px solid;\n}\n\n.captain-groups {\n  display: grid;\n  grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));\n  gap: 0.75rem;\n  margin-bottom: 1.5rem;\n}\n\n.captain-groups > div {\n  padding: 0.8rem;\n  border-bottom: 4px solid;\n  border-radius: 0.5rem;\n}\n\n.captain-groups h4 {\n  margin: 0 0 0.5rem;\n}\n\n.captain-groups p {\n  margin: 0;\n}\n\n.captain-only {\n  background: #e0ede5;\n  border-color: #39816a;\n}\n\n.deputy-only {\n  background: #e1eaf5;\n  border-color: #466b9b;\n}\n\n.captain-shared {\n  background: #eee3f4;\n  border-color: #846195;\n}\n\n.captain-uncovered {\n  background: #f3e8de;\n  border-color: #af784d;\n}\n\n.captain-ranking {\n  max-height: 65vh;\n}\n\n.captain-ranking .captain-selected > th,\n.captain-ranking .captain-selected > td {\n  background: #e4eee8;\n  font-weight: 700;\n}\n\n.council-candidates {\n  border: 1px solid var(--border);\n  border-radius: 0.8rem;\n  padding: 1rem;\n  margin: 1rem 0;\n}\n\n.council-options {\n  display: grid;\n  grid-template-columns: repeat(auto-fit, minmax(230px, 1fr));\n  gap: 0.65rem;\n}\n\n.council-option {\n  display: flex;\n  align-items: center;\n  gap: 0.65rem;\n  padding: 0.75rem;\n  border: 1px solid var(--border);\n  border-radius: 0.5rem;\n  cursor: pointer;\n}\n\n.council-option:has(input:checked) {\n  background: #e4eee8;\n  border-color: #39816a;\n}\n\n.council-option input {\n  width: auto;\n  flex-shrink: 0;\n}\n\n.council-option small {\n  display: block;\n  margin-top: 0.35rem;\n}\n\n.relation-density { color: #263b48; }\n.relation-legend { font-size: .8rem; line-height: 1.6; }\n.relation-legend small { display: block; color: #454b43; }\n.summary-method { grid-column: 1 / -1; padding: 1rem; background: #fff; border: 1px solid var(--border); border-radius: 1rem; }\n.summary-method summary { cursor: pointer; font-weight: 600; }\n.summary-method p { max-width: 90ch; line-height: 1.6; }\n.network-controls { display: flex; flex-wrap: wrap; gap: 1rem; align-items: center; margin: 1rem 0; }\n.network-controls label { display: flex; flex-wrap: wrap; align-items: center; gap: .5rem; }\n.network-controls select { max-width: 100%; }\n.network-controls output { min-width: 3ch; }\n.network canvas { touch-action: none; cursor: pointer; }\n.network-details { min-height: 3em; }\n\n.team-summary-header, .team-summary-wide { grid-column: 1 / -1; min-width: 0; }\n.team-summary-header h2 { margin-bottom: .3rem; }\n.team-summary-header label { display: flex; align-items: center; gap: .6rem; }\n.team-summary-header select { max-width: 100%; }\n.team-graph { padding: 1rem; background: #fff; border: 1px solid var(--border); border-radius: 1rem; }\n.team-graph > summary { cursor: pointer; font-weight: 600; }\n.team-community-legend { display: flex; flex-wrap: wrap; gap: 1rem; margin: 1rem 0; }\n.team-community-legend > div { display: flex; flex-wrap: wrap; align-items: center; gap: .4rem; }\n.team-player-link { background: transparent; color: #245577; padding: .3rem .5rem; border: 1px solid #ccd6dc; border-radius: .4rem; text-align: left; }\n.team-player-link:hover { background: #eaf1f6; }\n.team-player-link:focus-visible { outline: 2px solid #245577; outline-offset: 2px; }\n.summary-card small { line-height: 1.5; }\n\n.summary-compact { display: flex; align-items: center; justify-content: space-between; flex-wrap: wrap; gap: .6rem; margin-bottom: 1rem; }\n.summary-compact.hidden { display: none; }\n.summary-compact button { padding: .45rem .8rem; }\n.team-dashboard { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 1rem; min-width: 0; }\n.team-dashboard .summary-card { padding: 1rem; min-width: 0; overflow-wrap: anywhere; }\n.team-dashboard .summary-card > strong { font-size: 1.5rem; }\n.team-dashboard .summary-card details { font-size: .9rem; }\n.team-dashboard .summary-card summary { cursor: pointer; }\n.team-dashboard .summary-card .team-player-link { margin-top: .4rem; }\n.view-panel, .view-container, .network, .network-controls { min-width: 0; }\n.network { grid-template-columns: minmax(0, 1fr); }\n.network canvas { max-width: 100%; }\n.dual-view { grid-template-columns: repeat(2, minmax(0, 1fr)); }\n.dual-view .team-dashboard { grid-template-columns: repeat(2, minmax(0, 1fr)); }\n@media (max-width: 900px) {\n  .team-dashboard { grid-template-columns: repeat(2, minmax(0, 1fr)); }\n  .dual-view { grid-template-columns: minmax(0, 1fr); }\n}\n@media (max-width: 480px) {\n  .team-dashboard, .dual-view .team-dashboard { grid-template-columns: minmax(0, 1fr); }\n  .network-controls { align-items: stretch; }\n  .network-controls label { min-width: 0; width: 100%; }\n  .network-controls select { min-width: 0; width: 100%; }\n}\n\n.team-category-filters { display: flex; flex-wrap: wrap; gap: .5rem; }\n.team-category-filters button { background: #fff; color: var(--ink); border: 1px solid var(--border); padding: .5rem .9rem; }\n.team-category-filters button[aria-pressed=\"true\"] { background: var(--accent-2); color: #fff; }\n.team-category-filters button:focus-visible { outline: 2px solid var(--accent-2); outline-offset: 2px; }\n.team-graph > h3, .summary-method > h3 { margin-top: 0; }\n\n.team-reading { grid-column: 1 / -1; padding: 1.1rem 1.3rem; border: 1px solid var(--border); border-left: 5px solid #687680; border-radius: .8rem; background: #f4f6f7; }\n.team-reading h3 { margin: 0 0 .6rem; font-size: 1.3rem; }\n.team-reading p { line-height: 1.55; margin: .6rem 0; max-width: 95ch; }\n.team-reading-connected { background: #edf4f8; border-left-color: #356784; }\n.team-reading-attention { background: #fff7e8; border-left-color: #95651f; }\n";
  const INLINE_APP = "(() => {\n  const fileInput = document.getElementById(\"file-input\");\n  const importCodeInput = document.getElementById(\"import-code\");\n  const importCodeBtn = document.getElementById(\"import-code-btn\");\n  const datasetBox = document.getElementById(\"dataset-box\");\n  const mainTabs = Array.from(document.querySelectorAll(\".main-tab\"));\n  const analysisSection = document.getElementById(\"analysis-section\");\n  const generatorSection = document.getElementById(\"generator-section\");\n  const twFormTitle = document.getElementById(\"tw-form-title\");\n  const twFormLimit = document.getElementById(\"tw-form-limit\");\n  const twFormPlayers = document.getElementById(\"tw-form-players\");\n  const twFormQuestions = document.getElementById(\"tw-form-questions\");\n  const twQuestionSetSelect = document.getElementById(\"tw-question-set-select\");\n  const twQuestionSetLoad = document.getElementById(\"tw-question-set-load\");\n  const twQuestionFileInput = document.getElementById(\"tw-question-file-input\");\n  const twQuestionSetStatus = document.getElementById(\"tw-question-set-status\");\n  const twFormCategories = document.getElementById(\"tw-form-categories\");\n  const twFormConvert = document.getElementById(\"tw-form-convert\");\n  const twFormCopy = document.getElementById(\"tw-form-copy\");\n  const twFormDownload = document.getElementById(\"tw-form-download\");\n  const twFormDownloadQuestions = document.getElementById(\"tw-form-download-questions\");\n  const twFormOutput = document.getElementById(\"tw-form-output\");\n  const twFormPreview = document.getElementById(\"tw-form-preview\");\n  const datasetSelect = document.getElementById(\"dataset-select\");\n  const datasetManager = document.getElementById(\"dataset-manager\");\n  const compareRow = document.getElementById(\"compare-row\");\n  const compareNote = document.getElementById(\"compare-note\");\n  const compareSelectA = document.getElementById(\"compare-a\");\n  const compareSelectB = document.getElementById(\"compare-b\");\n  const statusEl = document.getElementById(\"status\");\n  const summaryEl = document.getElementById(\"summary\");\n  const viewsEl = document.getElementById(\"views\");\n  const viewContainer = document.getElementById(\"view-container\");\n  const exportLinkBtn = document.getElementById(\"export-link-btn\");\n  const exportCsvBtn = document.getElementById(\"export-csv-btn\");\n  const exportHtmlBtn = document.getElementById(\"export-html-btn\");\n  const exportBox = document.getElementById(\"export-box\");\n  const exportLinkInput = document.getElementById(\"export-link\");\n  const copyLinkBtn = document.getElementById(\"copy-link-btn\");\n  const tabs = Array.from(document.querySelectorAll(\".tab\"));\n\n  const CATEGORY_MAP = new Map([\n    [\"Immagina di andare in trasferta. Chi vorresti in camera con te? (Seleziona 3)\", \"Sociali\"],\n    [\"Immagina di andare in trasferta. Chi non vorresti in camera con te? (Seleziona 3)\", \"Sociali\"],\n    [\"Chi preferiresti che l'allenatore avesse scelto come capitano della squadra? (Seleziona 3)\", \"Attitudinali\"],\n    [\"Chi non sarebbe adatta a fare il capitano? (Seleziona 3)\", \"Attitudinali\"],\n    [\"Immagina di giocare una partita decisiva. Chi vorresti con te in campo? (Seleziona 3)\", \"Tecniche\"],\n    [\"Chi non vorresti con te in campo in una partita decisiva? (Seleziona 3)\", \"Tecniche\"],\n    [\"Sei al tie-break (set dello spareggio). Chi secondo te dovrebbe giocare? (Seleziona 3)\", \"Tecniche\"],\n    [\"Chi non dovrebbe giocare al tie-break? (Seleziona 3)\", \"Tecniche\"],\n    [\"Durante l'allenamento, in un esercizio a coppie, chi vorresti con te? (Seleziona 3)\", \"Attitudinali\"],\n    [\"Durante l'allenamento, chi non vorresti come compagna in un esercizio a coppie? (Seleziona 3)\", \"Attitudinali\"],\n    [\"Durante l'allenamento, chi secondo te d\u00e0 sempre il massimo? (Seleziona 3)\", \"Attitudinali\"],\n    [\"Chi secondo te non d\u00e0 sempre il massimo durante l'allenamento? (Seleziona 3)\", \"Attitudinali\"],\n    [\"In un momento decisivo della partita, chi vorresti andasse a battere? (Seleziona 3)\", \"Tecniche\"],\n    [\"In un momento decisivo, chi preferiresti non mandare a battere? (Seleziona 3)\", \"Tecniche\"],\n    [\"Sei l'alzatore, sul 24-23 per la tua squadra. A chi alzi il pallone? (Seleziona 3)\", \"Tecniche\"],\n    [\"Chi non vorresti che attaccasse sul 24-23? (Seleziona 3)\", \"Tecniche\"],\n    [\"Se una sera sei sola, con chi ti piacerebbe uscire? (Seleziona 3)\", \"Sociali\"],\n    [\"Con chi non ti andrebbe di uscire una sera? (Seleziona 3)\", \"Sociali\"],\n    [\"Devi creare una squadra forte per vincere con altre 3 persone. Chi scegli? (Seleziona 3)\", \"Tecniche\"],\n    [\"Chi non sceglieresti per creare una squadra forte? (Seleziona 3)\", \"Tecniche\"],\n    [\"Chi tra le tue compagne pu\u00f2 dare il maggior contributo in un momento critico della partita? (Seleziona 3)\", \"Attitudinali\"],\n    [\"Chi non pensi possa contribuire in un momento critico della partita? (Seleziona 3)\", \"Attitudinali\"],\n    [\"Hai un problema e vuoi confrontarti con delle compagne di squadra. Con chi ne parli? (Seleziona 3)\", \"Sociali\"],\n    [\"Con chi non ti confronteresti per parlare di un problema? (Seleziona 3)\", \"Sociali\"],\n    [\"La squadra ha dei problemi. Chi potrebbe farsi portavoce presso l\u2019allenatore o i dirigenti? (Seleziona 3)\", \"Attitudinali\"],\n    [\"Chi non sarebbe adatta a farsi portavoce della squadra? (Seleziona 3)\", \"Attitudinali\"],\n    [\"Chi sono secondo te le pi\u00f9 forti della squadra? (Seleziona 3)\", \"Tecniche\"],\n    [\"Chi sono secondo te le pi\u00f9 scarse della squadra? (Seleziona 3)\", \"Tecniche\"],\n    [\"Chi sono le compagne pi\u00f9 simpatiche? (Seleziona 3)\", \"Sociali\"],\n    [\"Chi sono le compagne pi\u00f9 antipatiche? (Seleziona 3)\", \"Sociali\"]\n  ]);\n\n  const CATEGORIES = [\"Tecniche\", \"Attitudinali\", \"Sociali\"];\n  const CATEGORY_MAP_NORMALIZED = new Map(\n    Array.from(CATEGORY_MAP.entries()).map(([question, category]) => [\n      normalizeQuestion(question),\n      category\n    ])\n  );\n\n  const playerSelections = new WeakMap();\n  let playerCompareMode = \"datasets\";\n  let playerCompareDatasetId = null;\n  let playerCompareName = null;\n  let playerCompareNames = [];\n  const renderers = new Map();\n  const datasets = [];\n  let currentAnalysis = null;\n  let currentDatasetId = null;\n  let datasetCounter = 1;\n  let visibleDatasetIds = new Set();\n  let hasVisibleState = false;\n  let latestTeamweaveScript = \"\";\n  let isRestoringDatasets = false;\n  const DATASETS_KEY = \"teamweave:datasets\";\n  const DATASET_STATE_KEY = \"teamweave:datasetState\";\n  const QUESTION_SET_CHOICE_KEY = \"teamweave:generatorQuestionSet\";\n  const VIEW_KEY = \"teamweave:lastView\";\n  const LINK_PARAM = \"data\";\n  const QUESTION_SETS_DIR = \"question-sets/\";\n  const DEFAULT_QUESTION_SETS = [\n    { name: \"Set Domande 1\", url: \"question-sets/Set%20Domande%201.txt\" }\n  ];\n  const PALETTE = {\n    posMatrix: [\"#ffffff\", \"#00a933\"],\n    posTotals: [\"#ffffff\", \"#81d41a\"],\n    negMatrix: [\"#ffffff\", \"#ff0000\"],\n    negTotals: [\"#ffffff\", \"#800080\"],\n    nonRic: [\"#ffffff\", \"#ff8000\"],\n    network: [\"#d73027\", \"#fee08b\", \"#1a9850\"]\n  };\n  const IS_EXPORT_MODE = Boolean(window.TEAMWEAVE_EXPORT_MODE);\n  const EXPORT_ORDER = Array.isArray(window.TEAMWEAVE_EXPORT_ORDER)\n    ? window.TEAMWEAVE_EXPORT_ORDER.slice()\n    : null;\n  const INLINE_STYLES = \"__INLINE_STYLES__\";\n  const INLINE_APP = \"__INLINE_APP__\";\n\n\n  if (\"serviceWorker\" in navigator && !window.TEAMWEAVE_DISABLE_SW) {\n    window.addEventListener(\"load\", () => {\n      navigator.serviceWorker.register(\"sw.js\").then((registration) => {\n        registration.update().catch(() => undefined);\n        registration.addEventListener(\"updatefound\", () => {\n          const newWorker = registration.installing;\n          if (!newWorker) {\n            return;\n          }\n          newWorker.addEventListener(\"statechange\", () => {\n            if (newWorker.state === \"installed\" && navigator.serviceWorker.controller) {\n              newWorker.postMessage({ type: \"SKIP_WAITING\" });\n            }\n          });\n        });\n      }).catch(() => undefined);\n\n      navigator.serviceWorker.addEventListener(\"controllerchange\", () => {\n        window.location.reload();\n      });\n    });\n  }\n\n  fileInput.addEventListener(\"change\", (event) => {\n    const files = Array.from(event.target.files || []);\n    if (!files.length) {\n      return;\n    }\n    readFiles(files);\n    event.target.value = \"\";\n  });\n\n  datasetSelect.addEventListener(\"change\", () => {\n    setCurrentDataset(datasetSelect.value);\n  });\n\n  compareSelectA.addEventListener(\"change\", () => {\n    ensureCompareSelection();\n    const active = getActiveView() || \"responses\";\n    renderView(active);\n    saveDatasetState();\n    updateDatasetManager();\n  });\n\n  compareSelectB.addEventListener(\"change\", () => {\n    ensureCompareSelection();\n    const active = getActiveView() || \"responses\";\n    renderView(active);\n    saveDatasetState();\n    updateDatasetManager();\n  });\n\n  importCodeBtn.addEventListener(\"click\", async () => {\n    const value = importCodeInput.value;\n    if (!value || !value.trim()) {\n      setStatus(\"Incolla un codice prima di importare.\", true);\n      return;\n    }\n    const decoded = await decodeLinkPayload(extractCode(value));\n    let csv = null;\n    if (decoded && decoded.kind === \"bytes\") {\n      csv = unpackCsvFromBinary(decoded.value);\n    } else if (decoded && decoded.kind === \"text\") {\n      csv = decodePackedCsv(decoded.value);\n    }\n    if (!csv) {\n      setStatus(\"Codice non valido.\", true);\n      return;\n    }\n    loadCsv(csv, { name: `Codice ${datasetCounter}`, persist: true });\n    datasetCounter += 1;\n  });\n\n  exportLinkBtn.addEventListener(\"click\", async () => {\n    const dataset = getCurrentDataset();\n    if (!dataset) {\n      setStatus(\"Carica un CSV prima di creare il codice.\", true);\n      return;\n    }\n    let payload = dataset.csv;\n    try {\n      payload = packCsvForLink(dataset.csv);\n    } catch (error) {\n      payload = dataset.csv;\n    }\n    const encoded = await encodeLinkPayload(payload);\n    exportLinkInput.value = encoded;\n    exportBox.classList.remove(\"hidden\");\n  });\n\n  copyLinkBtn.addEventListener(\"click\", async () => {\n    const value = exportLinkInput.value;\n    if (!value) {\n      return;\n    }\n    try {\n      await navigator.clipboard.writeText(value);\n      setStatus(\"Codice copiato negli appunti.\", false);\n    } catch (error) {\n      setStatus(\"Impossibile copiare il codice.\", true);\n    }\n  });\n\n  exportCsvBtn.addEventListener(\"click\", () => {\n    const dataset = getCurrentDataset();\n    if (!dataset) {\n      setStatus(\"Nessun CSV salvato in memoria.\", true);\n      return;\n    }\n    downloadCsv(dataset.csv);\n  });\n\n  exportHtmlBtn.addEventListener(\"click\", async () => {\n    const dataset = getCurrentDataset();\n    if (!dataset) {\n      setStatus(\"Carica un CSV prima di esportare l'HTML.\", true);\n      return;\n    }\n    try {\n      const html = await buildStaticHtml(dataset);\n      downloadHtml(html, dataset.name);\n    } catch (error) {\n      setStatus(\"Impossibile esportare l'HTML.\", true);\n    }\n  });\n\n\n  tabs.forEach((tab) => {\n    tab.addEventListener(\"click\", () => {\n      if (!currentAnalysis) {\n        return;\n      }\n      tabs.forEach((btn) => btn.classList.remove(\"active\"));\n      tab.classList.add(\"active\");\n      const view = tab.dataset.view;\n      saveView(view);\n      renderView(view);\n    });\n  });\n\n  mainTabs.forEach((tab) => {\n    tab.addEventListener(\"click\", () => {\n      mainTabs.forEach((btn) => btn.classList.remove(\"active\"));\n      tab.classList.add(\"active\");\n      const target = tab.dataset.main;\n      const isGenerator = target === \"generator\";\n      if (analysisSection) {\n        analysisSection.classList.toggle(\"hidden\", isGenerator);\n      }\n      if (generatorSection) {\n        generatorSection.classList.toggle(\"hidden\", !isGenerator);\n      }\n    });\n  });\n\n  initTeamweaveFormGenerator();\n  initializeFromStorage();\n\n  function readFile(file) {\n    return new Promise((resolve, reject) => {\n      const reader = new FileReader();\n      reader.onload = () => resolve(reader.result);\n      reader.onerror = () => reject(new Error(\"Impossibile leggere il file.\"));\n      reader.readAsText(file);\n    });\n  }\n\n  async function readFiles(files) {\n    for (const file of files) {\n      try {\n        const content = await readFile(file);\n        loadCsv(content, { name: file.name, persist: true });\n      } catch (error) {\n        setStatus(\"Impossibile leggere il file.\", true);\n      }\n    }\n  }\n\n  function loadCsv(text, options = {}) {\n    const { name = `Dataset ${datasets.length + 1}`, persist = true, replaceAll = false } = options;\n    try {\n      const dataset = createDatasetFromCsv(text, name);\n      if (replaceAll) {\n        datasets.length = 0;\n        visibleDatasetIds.clear();\n        hasVisibleState = false;\n      }\n      datasets.push(dataset);\n      visibleDatasetIds.add(dataset.id);\n      datasetCounter = Math.max(datasetCounter, datasets.length + 1);\n      saveDatasets();\n      setCurrentDataset(dataset.id, { persist, includeInComparison: true });\n    } catch (error) {\n      setStatus(error.message, true);\n    }\n  }\n\n  function createDatasetFromCsv(text, name) {\n    const sanitized = text.replace(/^\\uFEFF/, \"\");\n    const { headers, rows } = parseCsv(sanitized);\n    const analysis = analyzeData(headers, rows);\n    return {\n      id: `ds-${Date.now()}-${Math.random().toString(16).slice(2, 8)}`,\n      name,\n      csv: sanitized,\n      analysis\n    };\n  }\n\n  function setStatus(message, isError) {\n    statusEl.textContent = message;\n    statusEl.classList.toggle(\"error\", isError);\n  }\n\n  function saveView(view) {\n    try {\n      localStorage.setItem(VIEW_KEY, view);\n    } catch (error) {\n      return;\n    }\n  }\n\n  function restoreView() {\n    try {\n      const cached = localStorage.getItem(VIEW_KEY);\n      if (!cached) {\n        return null;\n      }\n      const valid = tabs.some((tab) => tab.dataset.view === cached);\n      return valid ? cached : null;\n    } catch (error) {\n      return null;\n    }\n  }\n\n  function saveDatasets() {\n    try {\n      const payload = datasets\n        .filter((dataset) => dataset.name !== \"Ultimo CSV\")\n        .map((dataset) => ({\n          id: dataset.id,\n          name: dataset.name,\n          csv: dataset.csv\n        }));\n      localStorage.setItem(DATASETS_KEY, JSON.stringify(payload));\n    } catch (error) {\n      setStatus(\"Memoria del browser piena: impossibile salvare i dataset.\", true);\n    }\n  }\n\n  function pruneLegacyDatasets() {\n    let removed = false;\n    for (let i = datasets.length - 1; i >= 0; i -= 1) {\n      if (datasets[i].name === \"Ultimo CSV\") {\n        datasets.splice(i, 1);\n        removed = true;\n      }\n    }\n    if (removed) {\n      if (!datasets.some((dataset) => dataset.id === currentDatasetId)) {\n        currentDatasetId = datasets[0]?.id || null;\n      }\n      saveDatasets();\n    }\n    return removed;\n  }\n\n  function saveDatasetState() {\n    try {\n      const state = {\n        currentDatasetId,\n        compareA: compareSelectA?.value || null,\n        compareB: compareSelectB?.value || null,\n        visibleIds: Array.from(visibleDatasetIds)\n      };\n      localStorage.setItem(DATASET_STATE_KEY, JSON.stringify(state));\n    } catch (error) {\n      return;\n    }\n  }\n\n  function restoreDatasets() {\n    try {\n      const cached = localStorage.getItem(DATASETS_KEY);\n      if (!cached) {\n        return false;\n      }\n      const entries = JSON.parse(cached);\n      if (!Array.isArray(entries) || entries.length === 0) {\n        return false;\n      }\n      datasets.length = 0;\n      let removedLegacy = false;\n      entries.forEach((entry) => {\n        if (!entry || !entry.csv) {\n          return;\n        }\n        if (entry.name === \"Ultimo CSV\") {\n          removedLegacy = true;\n          return;\n        }\n        try {\n          const dataset = createDatasetFromCsv(entry.csv, entry.name || `Dataset ${datasets.length + 1}`);\n          dataset.id = entry.id || dataset.id;\n          datasets.push(dataset);\n        } catch (error) {\n          return;\n        }\n      });\n      pruneLegacyDatasets();\n      if (removedLegacy) {\n        saveDatasets();\n      }\n      if (!datasets.length) {\n        return false;\n      }\n      isRestoringDatasets = true;\n      datasetCounter = Math.max(datasetCounter, datasets.length + 1);\n      updateDatasetControls();\n      const stateRaw = localStorage.getItem(DATASET_STATE_KEY);\n      let nextId = datasets[0].id;\n      if (stateRaw) {\n        try {\n          const state = JSON.parse(stateRaw);\n          if (Array.isArray(state?.visibleIds)) {\n            hasVisibleState = true;\n            visibleDatasetIds = new Set(state.visibleIds);\n          }\n          if (state?.currentDatasetId && datasets.some((d) => d.id === state.currentDatasetId)) {\n            nextId = state.currentDatasetId;\n          }\n          if (state?.compareA) {\n            compareSelectA.value = state.compareA;\n          }\n          if (state?.compareB) {\n            compareSelectB.value = state.compareB;\n          }\n          ensureCompareSelection();\n        } catch (error) {\n          return false;\n        }\n      }\n      setCurrentDataset(nextId, { persist: false });\n      isRestoringDatasets = false;\n      saveDatasetState();\n      return true;\n    } catch (error) {\n      isRestoringDatasets = false;\n      return false;\n    }\n  }\n\n  async function restoreFromLink() {\n    const hash = location.hash.replace(/^#/, \"\");\n    if (!hash.startsWith(`${LINK_PARAM}=`)) {\n      return false;\n    }\n    const encoded = hash.slice(LINK_PARAM.length + 1);\n    const decoded = await decodeLinkPayload(encoded);\n    let csv = null;\n    if (decoded && decoded.kind === \"bytes\") {\n      csv = unpackCsvFromBinary(decoded.value);\n    } else if (decoded && decoded.kind === \"text\") {\n      csv = decodePackedCsv(decoded.value);\n    }\n    if (csv) {\n      loadCsv(csv, { name: \"Link dati\", persist: true, replaceAll: true });\n      return true;\n    }\n    return false;\n  }\n\n  function parseCsv(text) {\n    const rows = [];\n    let current = [];\n    let value = \"\";\n    let inQuotes = false;\n\n    for (let i = 0; i < text.length; i += 1) {\n      const char = text[i];\n      const next = text[i + 1];\n      if (char === '\"') {\n        if (inQuotes && next === '\"') {\n          value += '\"';\n          i += 1;\n        } else {\n          inQuotes = !inQuotes;\n        }\n      } else if (char === \",\" && !inQuotes) {\n        current.push(value);\n        value = \"\";\n      } else if ((char === \"\\n\" || char === \"\\r\") && !inQuotes) {\n        if (char === \"\\r\" && next === \"\\n\") {\n          i += 1;\n        }\n        current.push(value);\n        value = \"\";\n        if (current.some((cell) => cell.trim() !== \"\")) {\n          rows.push(current);\n        }\n        current = [];\n      } else {\n        value += char;\n      }\n    }\n    if (value.length || current.length) {\n      current.push(value);\n      if (current.some((cell) => cell.trim() !== \"\")) {\n        rows.push(current);\n      }\n    }\n\n    if (rows.length < 2) {\n      throw new Error(\"CSV non valido o vuoto.\");\n    }\n\n    const headers = rows[0].map((cell) => cell.trim());\n    const dataRows = rows.slice(1);\n\n    return { headers, rows: dataRows };\n  }\n\n  function analyzeData(headers, rows) {\n    const nameIndex = findNameColumn(headers);\n    const firstQuestionIndex = nameIndex + 1;\n    if (firstQuestionIndex >= headers.length) {\n      throw new Error(\"CSV senza colonne di domande riconoscibili.\");\n    }\n\n    const questionHeaders = headers.slice(firstQuestionIndex);\n    const questionMeta = questionHeaders.map((question, idx) => {\n      const tagged = extractCategoryTag(question);\n      const normalized = normalizeQuestion(tagged.question);\n      const category = tagged.category || CATEGORY_MAP_NORMALIZED.get(normalized) || null;\n      return {\n        question: tagged.question,\n        category,\n        positive: idx % 2 === 0\n      };\n    });\n    const posQuestionLabels = [];\n    const negQuestionLabels = [];\n    const posIndexByMeta = [];\n    const negIndexByMeta = [];\n    questionMeta.forEach((meta, idx) => {\n      if (meta.positive) {\n        posIndexByMeta[idx] = posQuestionLabels.length;\n        posQuestionLabels.push(meta.question);\n        return;\n      }\n      negIndexByMeta[idx] = negQuestionLabels.length;\n      negQuestionLabels.push(meta.question);\n    });\n\n    const names = [];\n    const nameIndexMap = new Map();\n    const normalizedMap = new Map();\n    const rowsNormalized = rows.map((row) => row.map((cell) => cell.trim()));\n\n    rowsNormalized.forEach((row) => {\n      const rawName = row[nameIndex] || \"\";\n      const normalized = normalizeName(rawName);\n      if (!normalized) {\n        return;\n      }\n      if (!nameIndexMap.has(normalized)) {\n        nameIndexMap.set(normalized, names.length);\n        normalizedMap.set(normalized, rawName.trim());\n        names.push(rawName.trim());\n      }\n    });\n\n    if (names.length === 0) {\n      throw new Error(\"Nessun nome trovato nella colonna 'Seleziona il tuo nome'.\");\n    }\n\n    const size = names.length;\n    const posMatrix = createMatrix(size, 0);\n    const negMatrix = createMatrix(size, 0);\n    const positiveByCategory = Object.fromEntries(CATEGORIES.map(category => [category, createMatrix(size, 0)]));\n    const leadershipPos = createMatrix(size, 0);\n    const leadershipNeg = createMatrix(size, 0);\n    const receivedPosByCat = initCategoryMap(names, CATEGORIES);\n    const receivedNegByCat = initCategoryMap(names, CATEGORIES);\n    const posReceivedByQuestion = createRectMatrix(size, posQuestionLabels.length, 0);\n    const negReceivedByQuestion = createRectMatrix(size, negQuestionLabels.length, 0);\n    const unknownSelections = new Set();\n    const missingCategories = new Set();\n\n    rowsNormalized.forEach((row) => {\n      const chooserRaw = row[nameIndex] || \"\";\n      const chooserKey = normalizeName(chooserRaw);\n      if (!chooserKey || !nameIndexMap.has(chooserKey)) {\n        return;\n      }\n      const chooserIndex = nameIndexMap.get(chooserKey);\n\n      questionMeta.forEach((meta, idx) => {\n        const cell = row[firstQuestionIndex + idx] || \"\";\n        const picks = splitNames(cell);\n        const seen = new Set();\n        if (!meta.category) {\n          if (cell.trim() !== \"\") {\n            missingCategories.add(meta.question);\n          }\n          return;\n        }\n\n        picks.forEach((pick) => {\n          const pickKey = normalizeName(pick);\n          if (!pickKey || seen.has(pickKey)) {\n            return;\n          }\n          seen.add(pickKey);\n          if (!nameIndexMap.has(pickKey)) {\n            unknownSelections.add(pick.trim());\n            return;\n          }\n          const pickIndex = nameIndexMap.get(pickKey);\n\n          if (meta.positive) {\n            if (chooserIndex !== pickIndex) {\n              posMatrix[chooserIndex][pickIndex] += 1;\n              positiveByCategory[meta.category][chooserIndex][pickIndex] += 1;\n              if (meta.category === \"Attitudinali\" || meta.category === \"Sociali\") {\n                leadershipPos[chooserIndex][pickIndex] += 1;\n              }\n            }\n            receivedPosByCat.get(pickKey)[meta.category] += 1;\n            const qIndex = posIndexByMeta[idx];\n            if (qIndex != null) {\n              posReceivedByQuestion[pickIndex][qIndex] += 1;\n            }\n          } else {\n            if (chooserIndex !== pickIndex) {\n              negMatrix[chooserIndex][pickIndex] += 1;\n              if (meta.category === \"Attitudinali\" || meta.category === \"Sociali\") {\n                leadershipNeg[chooserIndex][pickIndex] += 1;\n              }\n            }\n            receivedNegByCat.get(pickKey)[meta.category] += 1;\n            const qIndex = negIndexByMeta[idx];\n            if (qIndex != null) {\n              negReceivedByQuestion[pickIndex][qIndex] += 1;\n            }\n          }\n        });\n      });\n    });\n\n    const posRowSum = sumRows(posMatrix);\n    const posColSum = sumColumns(posMatrix);\n    const negRowSum = sumRows(negMatrix);\n    const negColSum = sumColumns(negMatrix);\n\n    const reciprociPos = buildReciprociMatrix(posMatrix);\n    const reciprociNeg = buildReciprociMatrix(negMatrix);\n\n    const forzaLegami = buildForzaMatrix(posMatrix);\n    const forzaAntagonismo = buildForzaMatrix(negMatrix);\n\n    const nonRicambiatePos = buildNonRicambiateMatrix(posMatrix, reciprociPos);\n\n    const reciprociPosRowSum = sumRows(reciprociPos);\n    const reciprociNegRowSum = sumRows(reciprociNeg);\n\n    const forzaLegamiRowSum = sumRows(forzaLegami);\n    const forzaAntagonismoRowSum = sumRows(forzaAntagonismo);\n    const nonRicambiateRowSum = sumRows(nonRicambiatePos);\n    const nonRicambiateColSum = sumColumns(nonRicambiatePos);\n\n    const summaryRows = names.map((name, index) => {\n      const key = normalizeName(name);\n      const posCats = receivedPosByCat.get(key);\n      const negCats = receivedNegByCat.get(key);\n      return {\n        name,\n        positiveReceived: {\n          Tecniche: posCats.Tecniche,\n          Attitudinali: posCats.Attitudinali,\n          Sociali: posCats.Sociali,\n          Totali: posColSum[index]\n        },\n        negativeReceived: {\n          Tecniche: negCats.Tecniche,\n          Attitudinali: negCats.Attitudinali,\n          Sociali: negCats.Sociali,\n          Totali: negColSum[index]\n        },\n        positiveGiven: posRowSum[index],\n        negativeGiven: reciprociNegRowSum[index],\n        reciprociPos: reciprociPosRowSum[index],\n        reciprociNeg: reciprociNegRowSum[index],\n        forzaLegami: forzaLegamiRowSum[index],\n        forzaAntagonismo: forzaAntagonismoRowSum[index],\n        nonRicambiateDate: nonRicambiateRowSum[index],\n        nonRicambiateRicevute: nonRicambiateColSum[index]\n      };\n    });\n\n    const averages = computeAverages(summaryRows);\n    const classifications = summaryRows.map((row) => {\n      const inflPos = classifyInfluence(row.positiveReceived.Totali, averages.positiveReceivedTotal);\n      const inflNeg = classifyInfluence(row.negativeReceived.Totali, averages.negativeReceivedTotal);\n      const byCategory = Object.fromEntries(CATEGORIES.map((category) => {\n        const positiveAverage = averages[`positiveReceived${category}`];\n        const negativeAverage = averages[`negativeReceived${category}`];\n        const positive = positiveAverage > 0\n          ? classifyInfluence(row.positiveReceived[category], positiveAverage) : \"Assente\";\n        const negative = negativeAverage > 0\n          ? classifyInfluence(row.negativeReceived[category], negativeAverage) : \"Assente\";\n        return [category, {\n          inflPos: positive,\n          inflNeg: negative,\n          label: synthesizeCategoryLabel(category, positive, negative)\n        }];\n      }));\n      const equilibrio = classifyBalance(\n        row.nonRicambiateDate,\n        row.nonRicambiateRicevute,\n        averages.nonRicambiateDate,\n        averages.nonRicambiateRicevute\n      );\n      return {\n        name: row.name,\n        inflPos,\n        inflNeg,\n        equilibrio,\n        byCategory,\n        label: CATEGORIES.map((category) => byCategory[category].label).join(\" \u00b7 \")\n      };\n    });\n\n    return {\n      headers,\n      rows: rowsNormalized,\n      names,\n      matrices: {\n        posMatrix,\n        positiveByCategory,\n        negMatrix,\n        leadershipPos,\n        leadershipNeg,\n        reciprociPos,\n        reciprociNeg,\n        forzaLegami,\n        forzaAntagonismo,\n        nonRicambiatePos\n      },\n      totals: {\n        posRowSum,\n        posColSum,\n        negRowSum,\n        negColSum,\n        reciprociPosRowSum,\n        reciprociNegRowSum,\n        forzaLegamiRowSum,\n        forzaAntagonismoRowSum,\n        nonRicambiateRowSum,\n        nonRicambiateColSum\n      },\n      questionMeta,\n      summaryRows,\n      averages,\n      classifications,\n      questionStats: {\n        posLabels: posQuestionLabels,\n        negLabels: negQuestionLabels,\n        posReceivedByQuestion,\n        negReceivedByQuestion\n      },\n      warnings: {\n        unknownSelections: Array.from(unknownSelections).sort(),\n        missingCategories: Array.from(missingCategories).sort()\n      }\n    };\n  }\n\n  function findNameColumn(headers) {\n    const idx = headers.findIndex((header) =>\n      header.toLowerCase().includes(\"seleziona il tuo nome\")\n    );\n    if (idx !== -1) {\n      return idx;\n    }\n    return 1;\n  }\n\n  function normalizeName(name) {\n    return name.trim().replace(/\\s+/g, \" \").toLowerCase();\n  }\n\n  function extractCategoryTag(question) {\n    const raw = String(question || \"\");\n    const match = raw.match(/^\\s*\\[(Tecniche|Attitudinali|Sociali)\\]\\s*/i);\n    if (!match) {\n      return { question: raw, category: null };\n    }\n    const cleaned = raw.slice(match[0].length).trim();\n    const lowered = match[1].toLowerCase();\n    const category = lowered.startsWith(\"tec\")\n      ? \"Tecniche\"\n      : lowered.startsWith(\"att\")\n        ? \"Attitudinali\"\n        : \"Sociali\";\n    return { question: cleaned || raw, category };\n  }\n\n  function normalizeQuestion(question) {\n    return question\n      .trim()\n      .replace(/[\u2019\u2018]/g, \"'\")\n      .replace(/\\s+/g, \" \")\n      .toLowerCase();\n  }\n\n  function escapeQuotes(text) {\n    return String(text || \"\")\n      .replace(/\\\\/g, \"\\\\\\\\\")\n      .replace(/\"/g, '\\\\\"')\n      .replace(/\\r?\\n/g, \"\\\\n\");\n  }\n\n  function splitNames(value) {\n    if (!value) {\n      return [];\n    }\n    return value\n      .split(\",\")\n      .map((part) => part.trim())\n      .filter(Boolean);\n  }\n\n  function createMatrix(size, fillValue) {\n    return Array.from({ length: size }, () => Array(size).fill(fillValue));\n  }\n\n  function createRectMatrix(rows, cols, fillValue) {\n    return Array.from({ length: rows }, () => Array(cols).fill(fillValue));\n  }\n\n  function initCategoryMap(names, categories) {\n    const map = new Map();\n    names.forEach((name) => {\n      const entry = {};\n      categories.forEach((cat) => {\n        entry[cat] = 0;\n      });\n      map.set(normalizeName(name), entry);\n    });\n    return map;\n  }\n\n  function sumRows(matrix) {\n    return matrix.map((row) => row.reduce((acc, value) => acc + value, 0));\n  }\n\n  function sumColumns(matrix) {\n    const size = matrix.length;\n    const sums = Array(size).fill(0);\n    matrix.forEach((row) => {\n      row.forEach((value, index) => {\n        sums[index] += value;\n      });\n    });\n    return sums;\n  }\n\n  function buildReciprociMatrix(matrix) {\n    const size = matrix.length;\n    const result = createMatrix(size, 0);\n    for (let i = 0; i < size; i += 1) {\n      for (let j = 0; j < size; j += 1) {\n        if (i === j) {\n          result[i][j] = 0;\n        } else if (matrix[i][j] > 0 && matrix[j][i] > 0) {\n          result[i][j] = 1;\n        }\n      }\n    }\n    return result;\n  }\n\n  function buildForzaMatrix(matrix) {\n    const size = matrix.length;\n    const result = createMatrix(size, 0);\n    for (let i = 0; i < size; i += 1) {\n      for (let j = 0; j < size; j += 1) {\n        if (i === j) {\n          result[i][j] = 0;\n        } else {\n          result[i][j] = Math.min(matrix[i][j], matrix[j][i]);\n        }\n      }\n    }\n    return result;\n  }\n\n  function buildNonRicambiateMatrix(matrix, reciproci) {\n    const size = matrix.length;\n    const result = createMatrix(size, 0);\n    for (let i = 0; i < size; i += 1) {\n      for (let j = 0; j < size; j += 1) {\n        if (matrix[i][j] > 0 && reciproci[i][j] === 0) {\n          result[i][j] = matrix[i][j];\n        }\n      }\n    }\n    return result;\n  }\n\n  function computeAverages(rows) {\n    const count = rows.length || 1;\n    const totals = {\n      positiveReceivedTecniche: 0,\n      positiveReceivedAttitudinali: 0,\n      positiveReceivedSociali: 0,\n      positiveReceivedTotal: 0,\n      negativeReceivedTecniche: 0,\n      negativeReceivedAttitudinali: 0,\n      negativeReceivedSociali: 0,\n      negativeReceivedTotal: 0,\n      positiveGiven: 0,\n      negativeGiven: 0,\n      reciprociPos: 0,\n      reciprociNeg: 0,\n      forzaLegami: 0,\n      forzaAntagonismo: 0,\n      nonRicambiateDate: 0,\n      nonRicambiateRicevute: 0\n    };\n\n    rows.forEach((row) => {\n      totals.positiveReceivedTecniche += row.positiveReceived.Tecniche;\n      totals.positiveReceivedAttitudinali += row.positiveReceived.Attitudinali;\n      totals.positiveReceivedSociali += row.positiveReceived.Sociali;\n      totals.positiveReceivedTotal += row.positiveReceived.Totali;\n      totals.negativeReceivedTecniche += row.negativeReceived.Tecniche;\n      totals.negativeReceivedAttitudinali += row.negativeReceived.Attitudinali;\n      totals.negativeReceivedSociali += row.negativeReceived.Sociali;\n      totals.negativeReceivedTotal += row.negativeReceived.Totali;\n      totals.positiveGiven += row.positiveGiven;\n      totals.negativeGiven += row.negativeGiven;\n      totals.reciprociPos += row.reciprociPos;\n      totals.reciprociNeg += row.reciprociNeg;\n      totals.forzaLegami += row.forzaLegami;\n      totals.forzaAntagonismo += row.forzaAntagonismo;\n      totals.nonRicambiateDate += row.nonRicambiateDate;\n      totals.nonRicambiateRicevute += row.nonRicambiateRicevute;\n    });\n\n    const averages = {};\n    Object.keys(totals).forEach((key) => {\n      averages[key] = totals[key] / count;\n    });\n    return averages;\n  }\n\n  function classifyInfluence(value, average) {\n    if (!Number.isFinite(value)) {\n      return \"\";\n    }\n    if (value >= average) {\n      return \"Alta\";\n    }\n    if (value >= average / 2) {\n      return \"Media\";\n    }\n    return \"Bassa\";\n  }\n\n  function synthesizeCategoryLabel(category, positive, negative) {\n    const labels = {\n      Tecniche: [\"Leader tecnica\", \"Leader tecnica controversa\", \"Poco apprezzata tecnicamente\", \"Apprezzata tecnicamente\", \"Valutazione tecnica mista\", \"Poco considerata tecnicamente\"],\n      Sociali: [\"Benvoluta nel gruppo\", \"Rapporti contrastanti\", \"Poco accolta nel gruppo\", \"Benvoluta nel gruppo\", \"Rapporti contrastanti\", \"Poco coinvolta socialmente\"],\n      Attitudinali: [\"Impegno riconosciuto\", \"Impegno discusso\", \"Scarso impegno percepito\", \"Impegno apprezzato\", \"Impegno percepito in modo misto\", \"Impegno poco riconosciuto\"]\n    };\n    if (positive === \"Assente\" && negative === \"Assente\") {\n      return `${category}: nessuna scelta`;\n    }\n    const options = labels[category];\n    if (positive === \"Alta\") {\n      return negative === \"Alta\" ? options[1] : options[0];\n    }\n    if (negative === \"Alta\") return options[2];\n    if (positive === \"Media\") {\n      return negative === \"Media\" ? options[4] : options[3];\n    }\n    return negative === \"Media\" ? options[4] : options[5];\n  }\n\n  function classifyBalance(nonRicDate, nonRicRecv, avgDate, avgRecv) {\n    if (!Number.isFinite(nonRicDate) || !Number.isFinite(nonRicRecv)) {\n      return \"\";\n    }\n    if (nonRicRecv - nonRicDate >= avgDate) {\n      return \"Selettiva\";\n    }\n    if (nonRicDate - nonRicRecv >= avgRecv) {\n      return \"Ignorata\";\n    }\n    return \"Bilanciata\";\n  }\n\n  function synthesizeLabel(inflPos, inflNeg, equilibrio) {\n    if (inflPos === \"Alta\") {\n      if (inflNeg === \"Alta\") {\n        if (equilibrio === \"Selettiva\") {\n          return \"Leader controversa\";\n        }\n        if (equilibrio === \"Bilanciata\") {\n          return \"Figura di riferimento\";\n        }\n        return \"Figura controversa\";\n      }\n      if (inflNeg === \"Media\") {\n        if (equilibrio === \"Selettiva\") {\n          return \"Leader silenziosa\";\n        }\n        if (equilibrio === \"Bilanciata\") {\n          return \"Benvoluta\";\n        }\n        return \"Stimata\";\n      }\n      if (equilibrio === \"Selettiva\") {\n        return \"Leader positiva\";\n      }\n      if (equilibrio === \"Bilanciata\") {\n        return \"Stimata\";\n      }\n      return \"Apprezzata\";\n    }\n\n    if (inflPos === \"Media\") {\n      if (inflNeg === \"Alta\") {\n        if (equilibrio === \"Ignorata\") {\n          return \"Invisibile e controversa\";\n        }\n        if (equilibrio === \"Bilanciata\") {\n          return \"Controversa\";\n        }\n        return \"Marginale\";\n      }\n      if (inflNeg === \"Media\") {\n        if (equilibrio === \"Selettiva\") {\n          return \"Bilanciata\";\n        }\n        if (equilibrio === \"Bilanciata\") {\n          return \"Neutrale\";\n        }\n        return \"Presenza discreta\";\n      }\n      if (equilibrio === \"Selettiva\") {\n        return \"Apprezzata\";\n      }\n      if (equilibrio === \"Bilanciata\") {\n        return \"Stimata\";\n      }\n      return \"Presenza discreta\";\n    }\n\n    if (inflNeg === \"Alta\") {\n      if (equilibrio === \"Ignorata\") {\n        return \"Esclusa\";\n      }\n      if (equilibrio === \"Bilanciata\") {\n        return \"Altruista\";\n      }\n      return \"Dispersa\";\n    }\n    if (inflNeg === \"Media\") {\n      if (equilibrio === \"Ignorata\") {\n        return \"Trascurata\";\n      }\n      return \"Non considerata\";\n    }\n    return \"Invisibile\";\n  }\n\n  // Binary directed ties: repeated nominations across questions count once.\n  // Density of mutual dyads and arc reciprocity have different denominators.\n  // Gest et al. (2011), doi:10.1007/s11121-011-0229-2.\n  function computeRelationMetrics(matrix) {\n    const n = matrix.length;\n    let directedTies = 0;\n    let mutualPairs = 0;\n    for (let i = 0; i < n; i += 1) {\n      for (let j = 0; j < n; j += 1) {\n        if (i !== j && matrix[i][j] > 0) directedTies += 1;\n        if (i < j && matrix[i][j] > 0 && matrix[j][i] > 0) mutualPairs += 1;\n      }\n    }\n    const possiblePairs = n * (n - 1) / 2;\n    return {\n      directedTies,\n      mutualPairs,\n      possiblePairs,\n      mutualDensity: possiblePairs ? mutualPairs / possiblePairs : null,\n      reciprocity: directedTies ? 2 * mutualPairs / directedTies : null\n    };\n  }\n\n  function graphComponents(adjacency) {\n    const seen = new Set();\n    const groups = [];\n    adjacency.forEach((_, start) => {\n      if (seen.has(start)) return;\n      const group = [start];\n      seen.add(start);\n      for (let cursor = 0; cursor < group.length; cursor += 1) {\n        adjacency[group[cursor]].forEach((next) => {\n          if (!seen.has(next)) { seen.add(next); group.push(next); }\n        });\n      }\n      groups.push(group.sort((a, b) => a - b));\n    });\n    return groups;\n  }\n\n  // Girvan\u2013Newman: recompute unweighted edge betweenness after each removal,\n  // choose the partition with maximum modularity on the ORIGINAL graph.\n  function detectTeamCommunities(adjacency) {\n    const degrees = adjacency.map(neighbors => neighbors.size);\n    const edgeCount = degrees.reduce((a, b) => a + b, 0) / 2;\n    let best = graphComponents(adjacency);\n    if (!edgeCount) return best;\n    const modularity = (groups) => groups.reduce((score, group) => {\n      const members = new Set(group);\n      const degreeSum = group.reduce((sum, i) => sum + degrees[i], 0);\n      const internal = group.reduce((sum, i) => sum + [...adjacency[i]].filter(j => members.has(j)).length, 0) / 2;\n      return score + internal / edgeCount - (degreeSum / (2 * edgeCount)) ** 2;\n    }, 0);\n    let bestScore = modularity(best);\n    const working = adjacency.map(neighbors => new Set(neighbors));\n    for (let removed = 0; removed < edgeCount; removed += 1) {\n      const scores = new Map();\n      working.forEach((_, source) => {\n        const predecessors = working.map(() => []);\n        const distance = working.map(() => -1);\n        const paths = working.map(() => 0);\n        const dependency = working.map(() => 0);\n        const queue = [source];\n        distance[source] = 0;\n        paths[source] = 1;\n        for (let cursor = 0; cursor < queue.length; cursor += 1) {\n          const v = queue[cursor];\n          working[v].forEach(w => {\n            if (distance[w] < 0) { distance[w] = distance[v] + 1; queue.push(w); }\n            if (distance[w] === distance[v] + 1) { paths[w] += paths[v]; predecessors[w].push(v); }\n          });\n        }\n        for (let cursor = queue.length - 1; cursor >= 0; cursor -= 1) {\n          const w = queue[cursor];\n          predecessors[w].forEach(v => {\n            const contribution = paths[v] / paths[w] * (1 + dependency[w]);\n            const key = `${Math.min(v, w)},${Math.max(v, w)}`;\n            scores.set(key, (scores.get(key) || 0) + contribution);\n            dependency[v] += contribution;\n          });\n        }\n      });\n      // Stable index order resolves equal scores; ties can yield other valid partitions.\n      let chosen = null;\n      let maximum = -1;\n      working.forEach((neighbors, i) => [...neighbors].sort((a, b) => a - b).forEach(j => {\n        if (i < j && scores.get(`${i},${j}`) > maximum + 1e-10) {\n          maximum = scores.get(`${i},${j}`); chosen = [i, j];\n        }\n      }));\n      if (!chosen) break;\n      working[chosen[0]].delete(chosen[1]);\n      working[chosen[1]].delete(chosen[0]);\n      const groups = graphComponents(working);\n      const score = modularity(groups);\n      if (score > bestScore + 1e-10) { bestScore = score; best = groups; }\n    }\n    return best;\n  }\n\n  function computeTeamStructure(matrix) {\n    const adjacency = matrix.map(() => new Set());\n    matrix.forEach((row, i) => row.forEach((value, j) => {\n      if (i !== j && value > 0 && matrix[j][i] > 0) adjacency[i].add(j);\n    }));\n    const components = graphComponents(adjacency);\n    const isolated = adjacency.flatMap((neighbors, i) => neighbors.size ? [] : [i]);\n    const communities = detectTeamCommunities(adjacency).filter(group => group.some(i => adjacency[i].size));\n    let diameter = matrix.length > 1 && components.length === 1 ? 0 : null;\n    if (diameter !== null) {\n      adjacency.forEach((_, source) => {\n        const distances = adjacency.map(() => -1);\n        const queue = [source];\n        distances[source] = 0;\n        for (let cursor = 0; cursor < queue.length; cursor += 1) {\n          const v = queue[cursor];\n          adjacency[v].forEach(w => {\n            if (distances[w] < 0) { distances[w] = distances[v] + 1; queue.push(w); }\n          });\n        }\n        diameter = Math.max(diameter, ...distances);\n      });\n    }\n    return { components, isolated, communities, diameter,\n      largest: Math.max(0, ...components.map(group => group.length)),\n      reciprocal: matrix.map((row, i) => row.map((_, j) => adjacency[i].has(j) ? 1 : 0)) };\n  }\n\n  function describeTeamStructure(structure, names) {\n    const n = names.length;\n    if (n < 2) return {\n      tone: 'neutral', title: 'Dati insufficienti per leggere il gruppo',\n      explanation: 'Servono almeno due giocatrici nel CSV per osservare le relazioni.',\n      next: 'Verifica che siano state raccolte e importate le risposte della squadra.'\n    };\n    if (structure.isolated.length === n) return {\n      tone: 'attention', title: 'Non emergono scelte positive ricambiate',\n      explanation: 'In questa vista nessuna coppia si sceglie in entrambe le direzioni. Le eventuali scelte a senso unico non compaiono in questo grafo.',\n      next: 'Controlla le risposte e le scelte non ricambiate prima di interpretare il risultato: assenza di reciprocit\u00e0 osservata non significa assenza di rapporti.'\n    };\n    if (structure.components.length === 1) return {\n      tone: 'connected', title: 'Tutte le giocatrici sono collegate: un segnale positivo',\n      explanation: `Tutte le ${n} giocatrici fanno parte della stessa rete di scelte ricambiate, direttamente o attraverso altre compagne. Nessuna resta senza un collegamento reciproco.`,\n      next: structure.communities.length > 1\n        ? 'Ci sono sottogruppi, ma restano collegati tra loro: la loro presenza, da sola, non indica un problema. Esamina anche chi tiene in contatto i sottogruppi.'\n        : 'La rete comprende tutte. Per capire come sta la squadra, considera anche le scelte negative e il contesto delle risposte.'\n    };\n    const linkedGroups = structure.components.filter(group => group.length > 1);\n    const isolatedNames = structure.isolated.map(index => names[index]).join(', ');\n    return {\n      tone: 'attention',\n      title: linkedGroups.length > 1 ? 'Emergono gruppi senza collegamenti reciproci tra loro' : 'I legami ricambiati non coinvolgono tutte',\n      explanation: [\n        linkedGroups.length > 1 ? `Ci sono ${linkedGroups.length} gruppi collegati al proprio interno, ma separati dagli altri nel grafo. Il pi\u00f9 grande comprende ${structure.largest} giocatrici su ${n}.` : `La rete principale comprende ${structure.largest} giocatrici su ${n}.`,\n        isolatedNames ? `Senza scelte ricambiate in questa vista: ${isolatedNames}.` : 'Ogni giocatrice ha almeno una scelta ricambiata, ma non c\u2019\u00e8 un percorso che unisca tutta la squadra.'\n      ].join(' '),\n      next: 'Da approfondire: quali rapporti collegano questi gruppi nella vita di squadra? Confronta il grafo con le risposte individuali e con ci\u00f2 che osservi in allenamento; non etichettare le giocatrici come escluse.'\n    };\n  }\n\n  function renderTeamSummary(analysis, category = 'Totale', container) {\n    const summaryEl = container;\n    summaryEl.replaceChildren();\n    const header = document.createElement('div');\n    header.className = 'team-summary-header';\n    const heading = document.createElement('h2');\n    heading.textContent = 'Coesione: relazioni nella squadra';\n    const datasetName = document.createElement('p');\n    datasetName.className = 'note';\n    datasetName.textContent = `${datasets.find(dataset => dataset.analysis === analysis)?.name || 'Rilevazione corrente'} \u00b7 ${analysis.names.length} atlete presenti nel CSV \u00b7 scelte positive reciproche`;\n    const filters = document.createElement('div');\n    filters.className = 'team-category-filters';\n    filters.setAttribute('role', 'group');\n    filters.setAttribute('aria-label', 'Relazioni da analizzare');\n    ['Totale', 'Sociali', 'Tecniche', 'Attitudinali'].forEach(value => {\n      const button = document.createElement('button');\n      button.type = 'button';\n      button.textContent = value;\n      button.setAttribute('aria-pressed', String(value === category));\n      button.addEventListener('click', () => renderTeamSummary(analysis, value, container));\n      filters.appendChild(button);\n    });\n    const scope = document.createElement('p');\n    scope.className = 'note';\n    scope.textContent = category === 'Totale'\n      ? 'Totale: unisce le scelte sociali, tecniche e attitudinali. Due giocatrici possono ricambiarsi anche in categorie diverse.'\n      : `${category}: considera solo le scelte di questa categoria, per distinguere i diversi contesti delle relazioni.`;\n    header.append(heading, datasetName, filters, scope);\n    summaryEl.appendChild(header);\n    const questionCount = analysis.questionMeta.filter(meta => meta.positive && CATEGORIES.includes(meta.category) && (category === 'Totale' || meta.category === category)).length;\n    if (!questionCount) {\n      const empty = document.createElement('p');\n      empty.className = 'team-summary-wide note';\n      empty.textContent = `Nessuna domanda positiva riconosciuta nella categoria ${category}. Indicatori non disponibili: scegli un\u2019altra categoria.`;\n      summaryEl.appendChild(empty);\n      return;\n    }\n    const matrix = category === 'Totale' ? analysis.matrices.posMatrix : analysis.matrices.positiveByCategory[category];\n    const structure = computeTeamStructure(matrix);\n    const n = analysis.names.length;\n    const reading = describeTeamStructure(structure, analysis.names);\n    const overview = document.createElement('section');\n    overview.className = `team-reading team-reading-${reading.tone}`;\n    const readingTitle = document.createElement('h3'); readingTitle.textContent = reading.title;\n    const explanation = document.createElement('p'); explanation.textContent = reading.explanation;\n    const next = document.createElement('p'); next.textContent = reading.next;\n    const limit = document.createElement('p'); limit.className = 'note';\n    limit.textContent = 'Questa lettura riguarda i collegamenti osservati nel questionario: non \u00e8 un giudizio complessivo sul benessere o sul funzionamento della squadra.';\n    overview.append(readingTitle, explanation, next, limit);\n    summaryEl.appendChild(overview);\n    const graphDetails = document.createElement('section');\n    graphDetails.className = 'team-summary-wide team-graph';\n    const graphTitle = document.createElement('h3');\n    graphTitle.textContent = 'Comunit\u00e0 e collegamenti';\n    graphDetails.appendChild(graphTitle);\n    let canvas = null;\n    const colors = ['#4477aa', '#ee9944', '#228866', '#aa3377', '#8877bb', '#66aacc', '#aa7744', '#999933'];\n    const memberships = analysis.names.map(() => null);\n    structure.communities.forEach((group, index) => group.forEach(i => { memberships[i] = index; }));\n    const showGraph = () => {\n      if (canvas) return;\n      const network = renderNetworkSection({\n        title: category === 'Totale' ? 'Relazioni complessive' : `Relazioni ${category.toLowerCase()}`,\n        note: 'Colori = comunit\u00e0, grigio = nessun legame reciproco osservato. Dimensione = numero di collegamenti. Il filtro di forza modifica solo il grafo; gli indicatori descrivono la rete completa della vista selezionata.',\n        names: analysis.names, matrix: structure.reciprocal, strengthMatrix: buildForzaMatrix(matrix),\n        nodePalette: PALETTE.network, edgePalette: ['#aebcc5', '#334e68'], toggleId: undefined,\n        nodeColors: memberships.map(group => group === null ? '#b8bec5' : colors[group % colors.length]),\n        nodeGroups: memberships\n      });\n      network.querySelector('.network-legend .legend-row').remove();\n      graphDetails.appendChild(network);\n      canvas = network.querySelector('canvas');\n    };\n    const focusPlayer = index => {\n      showGraph();\n      canvas._networkState.selectedIndex = index;\n      canvas._networkState.onSelectionChange();\n      graphDetails.scrollIntoView({ behavior: 'smooth', block: 'nearest' });\n    };\n    const card = (title, value, note) => {\n      const el = document.createElement('div');\n      el.className = 'summary-card';\n      const titleEl = document.createElement('span'); titleEl.className = 'label'; titleEl.textContent = title;\n      const valueEl = document.createElement('strong'); valueEl.textContent = value;\n      const noteEl = document.createElement('small'); noteEl.textContent = note;\n      el.append(titleEl, valueEl, noteEl); summaryEl.appendChild(el); return el;\n    };\n    card('Sottogruppi rilevati', String(structure.communities.length), 'Sottogruppi individuati nei legami. Le giocatrici senza legami sono conteggiate separatamente.');\n    card('Distanza tra compagne', n < 2 ? 'Non applicabile' : structure.diameter === null ? 'Rete disconnessa' : `${structure.diameter} passaggi`,\n      structure.diameter === null ? `${structure.components.length} componenti separate: non tutte le giocatrici sono raggiungibili tra loro.` : 'Massimo dei percorsi pi\u00f9 brevi tra due giocatrici.');\n    card('Rete principale', `${structure.largest} su ${n}`, 'Giocatrici raggiungibili nella stessa rete, anche attraverso altre compagne.');\n    const isolatedCard = card('Senza scelte ricambiate', String(structure.isolated.length), 'Nella vista selezionata; non equivale a essere escluse dalla squadra.');\n    const playerButton = index => {\n      const button = document.createElement('button'); button.type = 'button'; button.className = 'team-player-link';\n      button.textContent = analysis.names[index]; button.addEventListener('click', () => focusPlayer(index)); return button;\n    };\n    if (structure.isolated.length) {\n      const names = document.createElement('div');\n      structure.isolated.forEach(index => names.appendChild(playerButton(index)));\n      isolatedCard.appendChild(names);\n    }\n    const legend = document.createElement('div'); legend.className = 'team-community-legend';\n    structure.communities.forEach((group, index) => {\n      const entry = document.createElement('div');\n      const title = document.createElement('strong'); title.textContent = `C${index + 1} \u00b7 ${group.length} atlete`;\n      title.style.borderLeft = `6px solid ${colors[index % colors.length]}`;\n      title.style.paddingLeft = '.5rem'; entry.appendChild(title);\n      group.forEach(i => entry.appendChild(playerButton(i))); legend.appendChild(entry);\n    });\n    graphDetails.appendChild(legend);\n    summaryEl.appendChild(graphDetails);\n    showGraph();\n    const metrics = computeRelationMetrics(matrix);\n    const method = document.createElement('section'); method.className = 'summary-method';\n    method.innerHTML = `<h3>Indicatori di dettaglio \u00b7 metodo e fonti</h3>\n      <p>Densit\u00e0 dei legami reciproci: <strong>${metrics.mutualDensity === null ? 'Non applicabile' : formatPercent(metrics.mutualDensity)}</strong> (${metrics.mutualPairs} coppie / ${metrics.possiblePairs} possibili). Reciprocit\u00e0: <strong>${metrics.reciprocity === null ? 'Non applicabile' : formatPercent(metrics.reciprocity)}</strong> (${2 * metrics.mutualPairs} legami diretti ricambiati / ${metrics.directedTies} osservati).</p>\n      <p>La rete usa ${questionCount} domande positive ${category === 'Totale' ? 'di tutte le categorie riconosciute' : 'della categoria selezionata'}. Basta una scelta in entrambe le direzioni, anche in domande diverse${category === 'Totale' ? ' e in categorie diverse' : ' della stessa categoria'}. I legami sono binari per questi indicatori; la forza nel grafo considera le ripetizioni.</p>\n      <p>Le comunit\u00e0 sono individuate con Girvan\u2013Newman: rimozione progressiva dei legami con maggiore edge betweenness, ricalcolata a ogni passo, e scelta della partizione con modularit\u00e0 massima. A parit\u00e0 di risultato viene conservata la prima partizione; i pareggi tra legami seguono l\u2019ordine delle atlete nel CSV. Le comunit\u00e0 sono esplorative, non gruppi certi. Le componenti sono invece parti senza alcun collegamento reciproco tra loro, incluse le singole giocatrici senza legami. Queste ultime sono escluse dal conteggio delle comunit\u00e0 e mostrate a parte.</p>\n      <p>Diametro e comunit\u00e0 si ispirano a <a href=\"https://journals.plos.org/plosone/article?id=10.1371/journal.pone.0194656\" target=\"_blank\" rel=\"noopener noreferrer\">van den Bos et al. (2018)</a>, studio su classi scolastiche. Algoritmo: <a href=\"https://doi.org/10.1103/PhysRevE.69.026113\" target=\"_blank\" rel=\"noopener noreferrer\">Newman e Girvan (2004)</a>. Componente pi\u00f9 grande e conteggio senza legami sono riepiloghi descrittivi complementari, non scale validate di coesione sportiva. Definizione della reciprocit\u00e0: <a href=\"https://doi.org/10.1007/s11121-011-0229-2\" target=\"_blank\" rel=\"noopener noreferrer\">Gest et al. (2011)</a>.</p>\n      <p>Nessun voto unico o fascia bassa/media/alta. Numero di atlete, domande e limiti alle nomine condizionano gli indicatori (<a href=\"https://www.sciencedirect.com/science/article/pii/S0378873308000257\" target=\"_blank\" rel=\"noopener noreferrer\">Faust, 2008</a>). Il CSV include solo le atlete riconosciute: risposte mancanti non sono prove di assenza di relazioni. I confronti richiedono condizioni di raccolta comparabili.</p>`;\n    summaryEl.appendChild(method);\n  }\n\n  function updateSummary(analysis) {\n    summaryEl.replaceChildren();\n    const count = document.createElement(\"span\");\n    count.textContent = `${analysis.names.length} atlete \u00b7 ${analysis.rows.length} risposte`;\n    summaryEl.appendChild(count);\n\n    const warnings = [];\n    if (analysis.warnings.unknownSelections.length) {\n      warnings.push(`Nomi fuori lista: ${analysis.warnings.unknownSelections.join(\", \")}`);\n    }\n    if (analysis.warnings.missingCategories.length) {\n      warnings.push(\"Alcune domande non sono mappate alle categorie.\");\n    }\n    if (warnings.length) {\n      setStatus(warnings.join(\" \"), true);\n    }\n  }\n\n  function getCurrentDataset() {\n    return datasets.find((dataset) => dataset.id === currentDatasetId) || null;\n  }\n\n  function removeDataset(id) {\n    const index = datasets.findIndex((dataset) => dataset.id === id);\n    if (index === -1) {\n      return;\n    }\n    datasets.splice(index, 1);\n    visibleDatasetIds.delete(id);\n    saveDatasets();\n    if (!datasets.length) {\n      currentDatasetId = null;\n      currentAnalysis = null;\n      summaryEl.classList.add(\"hidden\");\n      viewsEl.classList.add(\"hidden\");\n      viewContainer.innerHTML = \"\";\n      datasetBox.classList.add(\"hidden\");\n      saveDatasetState();\n      setStatus(\"Dataset rimosso.\", false);\n      return;\n    }\n    const nextId = datasets.some((dataset) => dataset.id === currentDatasetId) ? currentDatasetId : datasets[0].id;\n    setCurrentDataset(nextId, { persist: false });\n    setStatus(\"Dataset rimosso.\", false);\n  }\n\n  function ensureVisibleDatasetIds() {\n    if (IS_EXPORT_MODE) {\n      return false;\n    }\n    const validIds = new Set(datasets.map((dataset) => dataset.id));\n    let changed = false;\n    visibleDatasetIds.forEach((id) => {\n      if (!validIds.has(id)) {\n        visibleDatasetIds.delete(id);\n        changed = true;\n      }\n    });\n    if (!visibleDatasetIds.size && !hasVisibleState) {\n      datasets.forEach((dataset) => visibleDatasetIds.add(dataset.id));\n      changed = true;\n    }\n    return changed;\n  }\n\n  function getVisibleDatasetIds() {\n    if (IS_EXPORT_MODE) {\n      return new Set(datasets.map((dataset) => dataset.id));\n    }\n    ensureVisibleDatasetIds();\n    return new Set(visibleDatasetIds);\n  }\n\n  function getVisibleDatasets() {\n    const visibleIds = getVisibleDatasetIds();\n    return datasets.filter((dataset) => visibleIds.has(dataset.id));\n  }\n\n  function updateDatasetManager() {\n    if (!datasetManager) {\n      return;\n    }\n    datasetManager.textContent = \"\";\n    if (!datasets.length) {\n      return;\n    }\n    const visibleIds = getVisibleDatasetIds();\n    const list = document.createElement(\"div\");\n    list.className = \"dataset-manager-grid\";\n    datasets.forEach((dataset) => {\n      const row = document.createElement(\"div\");\n      row.className = \"dataset-manager-item\";\n\n      const toggleLabel = document.createElement(\"label\");\n      toggleLabel.className = \"dataset-manager-toggle\";\n      const checkbox = document.createElement(\"input\");\n      checkbox.type = \"checkbox\";\n      checkbox.checked = visibleIds.has(dataset.id);\n      checkbox.addEventListener(\"change\", () => {\n        if (checkbox.checked) {\n          visibleDatasetIds.add(dataset.id);\n        } else {\n          visibleDatasetIds.delete(dataset.id);\n        }\n        hasVisibleState = true;\n        const active = getActiveView() || \"responses\";\n        updateDatasetControls();\n        renderView(active);\n      });\n      const name = document.createElement(\"span\");\n      name.textContent = dataset.name;\n      toggleLabel.appendChild(checkbox);\n      toggleLabel.appendChild(name);\n\n      const orderGroup = document.createElement(\"div\");\n      orderGroup.className = \"dataset-manager-order\";\n      const radioA = document.createElement(\"input\");\n      radioA.type = \"radio\";\n      radioA.name = \"dataset-order-a\";\n      radioA.value = dataset.id;\n      radioA.checked = compareSelectA.value === dataset.id;\n      radioA.addEventListener(\"change\", () => {\n        if (!visibleDatasetIds.has(dataset.id)) {\n          visibleDatasetIds.add(dataset.id);\n          checkbox.checked = true;\n          hasVisibleState = true;\n        }\n        compareSelectA.value = dataset.id;\n        ensureCompareSelection();\n        const active = getActiveView() || \"responses\";\n        renderView(active);\n        saveDatasetState();\n        updateDatasetManager();\n      });\n      const labelA = document.createElement(\"label\");\n      labelA.appendChild(radioA);\n      labelA.appendChild(document.createTextNode(\"A\"));\n\n      const radioB = document.createElement(\"input\");\n      radioB.type = \"radio\";\n      radioB.name = \"dataset-order-b\";\n      radioB.value = dataset.id;\n      radioB.checked = compareSelectB.value === dataset.id;\n      radioB.addEventListener(\"change\", () => {\n        if (!visibleDatasetIds.has(dataset.id)) {\n          visibleDatasetIds.add(dataset.id);\n          checkbox.checked = true;\n          hasVisibleState = true;\n        }\n        compareSelectB.value = dataset.id;\n        ensureCompareSelection();\n        const active = getActiveView() || \"responses\";\n        renderView(active);\n        saveDatasetState();\n        updateDatasetManager();\n      });\n      const labelB = document.createElement(\"label\");\n      labelB.appendChild(radioB);\n      labelB.appendChild(document.createTextNode(\"B\"));\n\n      orderGroup.appendChild(labelA);\n      orderGroup.appendChild(labelB);\n\n      const removeButton = document.createElement(\"button\");\n      removeButton.type = \"button\";\n      removeButton.className = \"dataset-remove\";\n      removeButton.setAttribute(\"aria-label\", `Rimuovi dataset ${dataset.name}`);\n      removeButton.title = `Rimuovi dataset ${dataset.name}`;\n      removeButton.innerHTML = '<svg viewBox=\"0 0 24 24\" aria-hidden=\"true\" focusable=\"false\"><path d=\"M4 7h16M9 7V4h6v3m3 0-1 13H7L6 7m4 4v5m4-5v5\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2\" stroke-linecap=\"round\" stroke-linejoin=\"round\"/></svg>';\n      removeButton.addEventListener(\"click\", () => removeDataset(dataset.id));\n\n      row.appendChild(toggleLabel);\n      row.appendChild(orderGroup);\n      row.appendChild(removeButton);\n      list.appendChild(row);\n    });\n    datasetManager.appendChild(list);\n  }\n\n  function setCurrentDataset(id, options = {}) {\n    const { persist = true, includeInComparison = false } = options;\n    const visibleIds = getVisibleDatasetIds();\n    let targetId = id;\n    if (visibleIds.size && !visibleIds.has(targetId)) {\n      const fallback = datasets.find((entry) => visibleIds.has(entry.id));\n      targetId = fallback ? fallback.id : id;\n    }\n    const dataset = datasets.find((entry) => entry.id === targetId);\n    if (!dataset) {\n      return;\n    }\n    currentDatasetId = dataset.id;\n    currentAnalysis = dataset.analysis;\n    updateDatasetControls();\n    if (includeInComparison && !IS_EXPORT_MODE) {\n      selectNewDatasetForComparison(dataset.id);\n    }\n    if (!isRestoringDatasets) {\n      saveDatasetState();\n    }\n    updateSummary(dataset.analysis);\n    summaryEl.classList.remove(\"hidden\");\n    viewsEl.classList.remove(\"hidden\");\n    const selectedView = getActiveView() || restoreView() || \"responses\";\n    renderView(selectedView);\n    tabs.forEach((btn) => btn.classList.remove(\"active\"));\n    const activeTab = tabs.find((btn) => btn.dataset.view === selectedView) || tabs[0];\n    activeTab.classList.add(\"active\");\n    setStatus(\n      `Caricato: ${dataset.analysis.rows.length} risposte, ${dataset.analysis.names.length} atlete. (${dataset.name})`,\n      false\n    );\n    applyExportModeUI();\n  }\n\n  function selectNewDatasetForComparison(id) {\n    const visible = getVisibleDatasets();\n    if (visible.length < 2 || !visible.some(dataset => dataset.id === id)) return;\n    if (compareSelectA.value === id) {\n      compareSelectA.value = visible.find(dataset => dataset.id !== id).id;\n    }\n    compareSelectB.value = id;\n    updateDatasetManager();\n  }\n\n  function updateDatasetControls() {\n    if (!datasets.length) {\n      datasetBox.classList.add(\"hidden\");\n      return;\n    }\n    datasetBox.classList.remove(\"hidden\");\n    const visibleIds = getVisibleDatasetIds();\n    const visibleDatasets = getVisibleDatasets();\n    updateDatasetManager();\n    if (!visibleDatasets.length) {\n      currentDatasetId = null;\n      currentAnalysis = null;\n      summaryEl.classList.add(\"hidden\");\n      viewsEl.classList.add(\"hidden\");\n      viewContainer.classList.add(\"hidden\");\n      compareRow.classList.add(\"hidden\");\n      compareNote.classList.add(\"hidden\");\n      compareSelectA.value = \"\";\n      compareSelectB.value = \"\";\n      compareSelectA.selectedIndex = -1;\n      compareSelectB.selectedIndex = -1;\n      if (!isRestoringDatasets) {\n        saveDatasetState();\n      }\n      return;\n    }\n    if (currentDatasetId && !visibleIds.has(currentDatasetId)) {\n      setCurrentDataset(visibleDatasets[0].id, { persist: false });\n      return;\n    }\n    viewContainer.classList.remove(\"hidden\");\n    populateDatasetSelect(datasetSelect, currentDatasetId, visibleDatasets);\n    populateDatasetSelect(compareSelectA, compareSelectA.value, visibleDatasets);\n    populateDatasetSelect(compareSelectB, compareSelectB.value, visibleDatasets);\n    ensureCompareSelection();\n    const showCompare = visibleDatasets.length >= 2;\n    compareRow.classList.toggle(\"hidden\", !showCompare);\n    compareNote.classList.toggle(\"hidden\", !showCompare);\n    compareSelectA.disabled = !showCompare;\n    compareSelectB.disabled = !showCompare;\n    if (!isRestoringDatasets) {\n      saveDatasetState();\n    }\n    applyExportModeUI();\n  }\n\n  function applyExportModeUI() {\n    if (!IS_EXPORT_MODE) {\n      return;\n    }\n    const panel = document.querySelector(\".upload-panel\");\n    if (!panel) {\n      return;\n    }\n    const title = panel.querySelector(\"h2\");\n    if (title) {\n      title.textContent = \"Dataset caricati\";\n    }\n    const description = panel.querySelector(\"p\");\n    if (description) {\n      description.textContent = \"Seleziona uno o due dataset da visualizzare.\";\n    }\n    if (analysisSection) {\n      analysisSection.classList.remove(\"hidden\");\n    }\n    if (generatorSection) {\n      generatorSection.classList.add(\"hidden\");\n    }\n    if (mainTabs.length) {\n      mainTabs.forEach((btn) => {\n        btn.classList.toggle(\"active\", btn.dataset.main === \"analysis\");\n        btn.classList.add(\"hidden\");\n      });\n    }\n    panel.querySelectorAll(\n      \"button, .export-box, .import-box, .tw-form-box, .upload-row, .dataset-row, #compare-row, #compare-note, #status, #file-input, #import-code, #export-link\"\n    ).forEach((el) => {\n      el.classList.add(\"hidden\");\n    });\n    let picker = panel.querySelector(\".dataset-picker\");\n    if (!picker) {\n      picker = document.createElement(\"div\");\n      picker.className = \"dataset-picker\";\n      panel.appendChild(picker);\n    }\n    picker.innerHTML = \"\";\n    if (!datasets.length) {\n      const empty = document.createElement(\"p\");\n      empty.className = \"note\";\n      empty.textContent = \"Nessun dataset.\";\n      picker.appendChild(empty);\n      return;\n    }\n    const selectedIds = new Set(getExportSelectedIds());\n    datasets.forEach((dataset) => {\n      const label = document.createElement(\"label\");\n      label.className = \"dataset-option\";\n      const checkbox = document.createElement(\"input\");\n      checkbox.type = \"checkbox\";\n      checkbox.value = dataset.id;\n      checkbox.checked = selectedIds.has(dataset.id);\n      checkbox.addEventListener(\"change\", () => {\n        handleExportCheckboxChange(picker, checkbox);\n      });\n      const name = document.createElement(\"span\");\n      name.textContent = dataset.name;\n      label.appendChild(checkbox);\n      label.appendChild(name);\n      picker.appendChild(label);\n    });\n    if (selectedIds.size) {\n      summaryEl.classList.remove(\"hidden\");\n      viewsEl.classList.remove(\"hidden\");\n      viewContainer.classList.remove(\"hidden\");\n    }\n  }\n\n  function getExportSelectedIds() {\n    const ids = [];\n    if (compareSelectA?.value) {\n      ids.push(compareSelectA.value);\n    }\n    if (compareSelectB?.value && compareSelectB.value !== compareSelectA.value) {\n      ids.push(compareSelectB.value);\n    }\n    if (!ids.length && currentDatasetId) {\n      ids.push(currentDatasetId);\n    }\n    return ids;\n  }\n\n  function handleExportCheckboxChange(container, changed) {\n    const inputs = Array.from(container.querySelectorAll(\"input[type=\\\"checkbox\\\"]\"));\n    const selected = inputs.filter((input) => input.checked).map((input) => input.value);\n    applyExportSelection(selected);\n  }\n\n  function orderByExport(ids) {\n    if (!IS_EXPORT_MODE || !EXPORT_ORDER || !EXPORT_ORDER.length) {\n      return ids.slice();\n    }\n    const orderMap = new Map(EXPORT_ORDER.map((id, index) => [id, index]));\n    return ids\n      .map((id, index) => ({\n        id,\n        index,\n        order: orderMap.has(id) ? orderMap.get(id) : Number.MAX_SAFE_INTEGER\n      }))\n      .sort((a, b) => (a.order === b.order ? a.index - b.index : a.order - b.order))\n      .map((entry) => entry.id);\n  }\n\n  function applyExportSelection(ids) {\n    const unique = Array.from(new Set(ids));\n    if (!unique.length) {\n      currentDatasetId = null;\n      currentAnalysis = null;\n      compareSelectA.value = \"\";\n      compareSelectB.value = \"\";\n      compareSelectA.selectedIndex = -1;\n      compareSelectB.selectedIndex = -1;\n      summaryEl.classList.add(\"hidden\");\n      viewsEl.classList.add(\"hidden\");\n      viewContainer.classList.add(\"hidden\");\n      return;\n    }\n    summaryEl.classList.remove(\"hidden\");\n    viewsEl.classList.remove(\"hidden\");\n    viewContainer.classList.remove(\"hidden\");\n    if (unique.length === 1) {\n      compareSelectA.value = unique[0];\n      compareSelectB.value = unique[0];\n      setCurrentDataset(unique[0], { persist: false });\n      return;\n    }\n    const ordered = orderByExport(unique);\n    compareSelectA.value = ordered[0];\n    compareSelectB.value = ordered[1];\n    setCurrentDataset(ordered[0], { persist: false });\n  }\n\n  function populateDatasetSelect(select, selectedId, source = datasets) {\n    select.textContent = \"\";\n    source.forEach((dataset) => {\n      const option = document.createElement(\"option\");\n      option.value = dataset.id;\n      option.textContent = dataset.name;\n      select.appendChild(option);\n    });\n    const targetId = source.some((dataset) => dataset.id === selectedId)\n      ? selectedId\n      : source[0]?.id;\n    if (targetId) {\n      select.value = targetId;\n    }\n  }\n\n  function ensureCompareSelection() {\n    if (IS_EXPORT_MODE) {\n      return;\n    }\n    const visibleDatasets = getVisibleDatasets();\n    if (visibleDatasets.length < 2) {\n      if (visibleDatasets.length === 1) {\n        compareSelectA.value = visibleDatasets[0].id;\n        compareSelectB.value = visibleDatasets[0].id;\n      }\n      return;\n    }\n    const visibleIds = visibleDatasets.map((dataset) => dataset.id);\n    if (!visibleIds.includes(compareSelectA.value)) {\n      compareSelectA.value = visibleIds[0];\n    }\n    if (!visibleIds.includes(compareSelectB.value)) {\n      compareSelectB.value = visibleIds[1] || visibleIds[0];\n    }\n    if (compareSelectA.value === compareSelectB.value) {\n      const alternative = visibleIds.find((id) => id !== compareSelectA.value);\n      if (alternative) {\n        compareSelectB.value = alternative;\n      }\n    }\n  }\n\n  function getActiveView() {\n    const active = tabs.find((tab) => tab.classList.contains(\"active\"));\n    return active ? active.dataset.view : null;\n  }\n\n  function renderView(view) {\n    viewContainer.innerHTML = \"\";\n    const compareDatasets = getCompareDatasets();\n    if (!currentAnalysis && !compareDatasets) {\n      return;\n    }\n\n    if (view === \"confronto\") {\n      viewContainer.classList.remove(\"dual-view\");\n      viewContainer.appendChild(renderCompareSection());\n      return;\n    }\n\n    if (compareDatasets && view === \"giocatrice\") {\n      viewContainer.classList.remove(\"dual-view\");\n      viewContainer.appendChild(renderPlayerComparison(compareDatasets));\n      return;\n    }\n\n    if (compareDatasets) {\n      renderDualView(view, compareDatasets);\n      return;\n    }\n\n    viewContainer.classList.remove(\"dual-view\");\n    if (!renderers.has(view)) {\n      renderers.set(view, createRenderer(view));\n    }\n      renderers.get(view)(currentAnalysis, viewContainer);\n  }\n\n  function computeReciprocityIndex(matrix) {\n    const rowTotals = sumRows(matrix);\n    const denom = matrix.length - 1;\n    if (denom <= 0) {\n      return 0;\n    }\n    const total = rowTotals.reduce((acc, value) => acc + value / denom, 0);\n    return total / rowTotals.length;\n  }\n\n  function createRenderer(view) {\n    switch (view) {\n      case \"coesione\":\n        return (analysis, container) => {\n          const dashboard = document.createElement(\"div\");\n          dashboard.className = \"team-dashboard\";\n          container.appendChild(dashboard);\n          renderTeamSummary(analysis, \"Totale\", dashboard);\n        };\n      case \"matrix-pos\":\n        return (analysis, container) => {\n          container.appendChild(renderMatrixSection(\n            \"Matrice positiva\",\n            \"Conta quante volte ogni atleta ha scelto positivamente un'altra.\",\n            analysis.names,\n            analysis.matrices.posMatrix,\n            analysis.totals.posRowSum,\n            analysis.totals.posColSum,\n            \"Totale scelte fatte\",\n            {\n              matrix: { palette: PALETTE.posMatrix, scope: \"matrix\" },\n              totals: { palette: PALETTE.posTotals, scope: \"totals\" }\n            },\n            true,\n            \"Totale scelte ricevute\"\n          ));\n          appendNetworkForView(analysis, container, view);\n        };\n      case \"capitano\":\n        return (analysis, container) => {\n          container.appendChild(renderCaptainSection(analysis));\n        };\n      case \"giocatrice\":\n        return (analysis, container) => {\n          container.appendChild(renderPlayerSection(analysis));\n        };\n      case \"responses\":\n        return (analysis, container) => {\n          container.appendChild(renderResponsesSection(analysis));\n        };\n      case \"top-domande\":\n        return (analysis, container) => {\n          container.appendChild(renderTopQuestionsSection(analysis));\n        };\n      case \"top-ricevute\":\n        return (analysis, container) => {\n          container.appendChild(renderTopRecipientsSection(analysis));\n        };\n      case \"matrix-neg\":\n        return (analysis, container) => {\n          container.appendChild(renderMatrixSection(\n            \"Matrice negativa\",\n            \"Conta quante volte ogni atleta ha indicato negativamente un'altra.\",\n            analysis.names,\n            analysis.matrices.negMatrix,\n            analysis.totals.negRowSum,\n            analysis.totals.negColSum,\n            \"Totale scelte fatte\",\n            {\n              matrix: { palette: PALETTE.negMatrix, scope: \"matrix\" },\n              totals: { palette: PALETTE.negTotals, scope: \"totals\" }\n            },\n            true,\n            \"Totale scelte ricevute\"\n          ));\n          appendNetworkForView(analysis, container, view);\n        };\n      case \"reciproci-pos\":\n        return (analysis, container) => {\n          container.appendChild(renderReciprociSection(\n            \"Reciproci positivi\",\n            \"1 indica una scelta reciproca positiva.\",\n            analysis.names,\n            analysis.matrices.reciprociPos,\n            {\n              matrix: { palette: PALETTE.posMatrix, scope: \"matrix\" },\n              totals: { palette: PALETTE.posTotals, scope: \"totals\" }\n            }\n          ));\n          container.appendChild(renderNetworkSection({\n            title: \"Rete dei reciproci positivi\",\n            note: \"Il grafo mostra solo i legami reciproci positivi.\",\n            names: analysis.names,\n            matrix: analysis.matrices.reciprociPos,\n            strengthMatrix: analysis.matrices.forzaLegami,\n            nodePalette: PALETTE.network,\n            edgePalette: [\"#d5d8dc\", \"#1a9850\"],\n            toggleId: \"link-strength-toggle-pos\"\n          }));\n        };\n      case \"reciproci-neg\":\n        return (analysis, container) => {\n          container.appendChild(renderReciprociSection(\n            \"Reciproci negativi\",\n            \"1 indica un reciproco negativo.\",\n            analysis.names,\n            analysis.matrices.reciprociNeg,\n            {\n              matrix: { palette: PALETTE.negMatrix, scope: \"matrix\" },\n              totals: { palette: PALETTE.negTotals, scope: \"totals\" }\n            }\n          ));\n          container.appendChild(renderNetworkSection({\n            title: \"Rete dei reciproci negativi\",\n            note: \"Il grafo mostra solo i legami reciproci negativi.\",\n            names: analysis.names,\n            matrix: analysis.matrices.reciprociNeg,\n            strengthMatrix: analysis.matrices.forzaAntagonismo,\n            nodePalette: [...PALETTE.network].reverse(),\n            edgePalette: [\"#d5d8dc\", \"#d73027\"],\n            toggleId: \"link-strength-toggle-neg\"\n          }));\n        };\n      case \"forza-legami\":\n        return (analysis, container) => {\n          container.appendChild(renderMatrixSection(\n            \"Forza legami\",\n            \"Minimo tra scelte reciproche positive.\",\n            analysis.names,\n            analysis.matrices.forzaLegami,\n            analysis.totals.forzaLegamiRowSum,\n            null,\n            \"Totale forza\",\n            {\n              matrix: { palette: PALETTE.posMatrix, scope: \"combined\" },\n              totals: { palette: PALETTE.posMatrix, scope: \"combined\" }\n            },\n            false\n          ));\n        };\n      case \"forza-antagonismo\":\n        return (analysis, container) => {\n          container.appendChild(renderMatrixSection(\n            \"Forza antagonismo\",\n            \"Minimo tra scelte reciproche negative.\",\n            analysis.names,\n            analysis.matrices.forzaAntagonismo,\n            analysis.totals.forzaAntagonismoRowSum,\n            null,\n            \"Totale forza\",\n            {\n              matrix: { palette: PALETTE.negMatrix, scope: \"combined\" },\n              totals: { palette: PALETTE.negMatrix, scope: \"combined\" }\n            },\n            false\n          ));\n        };\n      case \"non-ricambiate\":\n        return (analysis, container) => {\n          container.appendChild(renderMatrixSection(\n            \"Positive non ricambiate\",\n            \"Scelte positive non ricambiate.\",\n            analysis.names,\n            analysis.matrices.nonRicambiatePos,\n            analysis.totals.nonRicambiateRowSum,\n            analysis.totals.nonRicambiateColSum,\n            \"Positive date e non ricambiate\",\n            {\n              matrix: { palette: PALETTE.nonRic, scope: \"combined\" },\n              totals: { palette: PALETTE.nonRic, scope: \"combined\" }\n            },\n            true,\n            \"Positive ricevute non ricambiate\"\n          ));\n        };\n      case \"riassunto\":\n        return (analysis, container) => {\n          container.appendChild(renderSummarySection(analysis));\n        };\n      case \"confronto\":\n        return (_, container) => {\n          container.appendChild(renderCompareSection());\n        };\n      default:\n        return () => undefined;\n    }\n  }\n\n  function appendNetworkForView(analysis, container, view) {\n    const config = getNetworkConfigForView(view, analysis);\n    if (!config) {\n      return;\n    }\n    container.appendChild(renderNetworkSection(config));\n  }\n\n  function getNetworkConfigForView(view, analysis) {\n    const mapping = {\n      \"matrix-pos\": {\n        title: \"Grafo scelte positive\",\n        note: \"Il grafo mostra le scelte positive ricevute.\",\n        matrix: transposeMatrix(analysis.matrices.posMatrix),\n        strengthMatrix: transposeMatrix(analysis.matrices.posMatrix),\n        nodePalette: PALETTE.network,\n        edgePalette: [\"#d5d8dc\", \"#1a9850\"]\n      },\n      \"matrix-neg\": {\n        title: \"Grafo scelte negative\",\n        note: \"Il grafo mostra le scelte negative ricevute.\",\n        matrix: transposeMatrix(analysis.matrices.negMatrix),\n        strengthMatrix: transposeMatrix(analysis.matrices.negMatrix),\n        nodePalette: [...PALETTE.network].reverse(),\n        edgePalette: [\"#d5d8dc\", \"#d73027\"]\n      },\n      \"reciproci-pos\": {\n        title: \"Rete dei reciproci positivi\",\n        note: \"Il grafo mostra solo i legami reciproci positivi.\",\n        matrix: analysis.matrices.reciprociPos,\n        strengthMatrix: analysis.matrices.forzaLegami,\n        nodePalette: PALETTE.network,\n        edgePalette: [\"#d5d8dc\", \"#1a9850\"]\n      },\n      \"reciproci-neg\": {\n        title: \"Rete dei reciproci negativi\",\n        note: \"Il grafo mostra solo i legami reciproci negativi.\",\n        matrix: analysis.matrices.reciprociNeg,\n        strengthMatrix: analysis.matrices.forzaAntagonismo,\n        nodePalette: [...PALETTE.network].reverse(),\n        edgePalette: [\"#d5d8dc\", \"#d73027\"]\n      },\n      \"forza-legami\": {\n        title: \"Grafo forza legami\",\n        note: \"Il grafo usa la forza dei legami positivi.\",\n        matrix: analysis.matrices.forzaLegami,\n        strengthMatrix: analysis.matrices.forzaLegami,\n        nodePalette: PALETTE.network,\n        edgePalette: [\"#d5d8dc\", \"#1a9850\"]\n      },\n      \"forza-antagonismo\": {\n        title: \"Grafo forza antagonismo\",\n        note: \"Il grafo usa la forza delle relazioni negative.\",\n        matrix: analysis.matrices.forzaAntagonismo,\n        strengthMatrix: analysis.matrices.forzaAntagonismo,\n        nodePalette: [...PALETTE.network].reverse(),\n        edgePalette: [\"#d5d8dc\", \"#d73027\"]\n      },\n      \"non-ricambiate\": {\n        title: \"Grafo positive non ricambiate\",\n        note: \"Il grafo mostra le scelte positive non ricambiate.\",\n        matrix: analysis.matrices.nonRicambiatePos,\n        strengthMatrix: analysis.matrices.nonRicambiatePos,\n        nodePalette: PALETTE.network,\n        edgePalette: [\"#d5d8dc\", \"#1a9850\"]\n      },\n      \"responses\": {\n        title: \"Grafo scelte positive\",\n        note: \"Il grafo mostra le scelte positive tra atlete.\",\n        matrix: analysis.matrices.posMatrix,\n        strengthMatrix: analysis.matrices.posMatrix,\n        nodePalette: PALETTE.network,\n        edgePalette: [\"#d5d8dc\", \"#1a9850\"]\n      },\n      \"riassunto\": {\n        title: \"Grafo scelte positive\",\n        note: \"Il grafo mostra le scelte positive tra atlete.\",\n        matrix: analysis.matrices.posMatrix,\n        strengthMatrix: analysis.matrices.posMatrix,\n        nodePalette: PALETTE.network,\n        edgePalette: [\"#d5d8dc\", \"#1a9850\"]\n      }\n    };\n\n    const config = mapping[view];\n    if (!config) {\n      return null;\n    }\n    return {\n      ...config,\n      names: analysis.names,\n      toggleId: `link-strength-toggle-${view}-${Math.random().toString(16).slice(2, 8)}`\n    };\n  }\n\n  function transposeMatrix(matrix) {\n    const size = matrix.length;\n    if (!size) {\n      return [];\n    }\n    const result = createMatrix(size, 0);\n    for (let i = 0; i < size; i += 1) {\n      for (let j = 0; j < size; j += 1) {\n        result[j][i] = matrix[i][j];\n      }\n    }\n    return result;\n  }\n\n  function getCompareDatasets() {\n    const visibleDatasets = getVisibleDatasets();\n    if (visibleDatasets.length < 2) {\n      return null;\n    }\n    const datasetA = visibleDatasets.find((dataset) => dataset.id === compareSelectA.value);\n    const datasetB = visibleDatasets.find((dataset) => dataset.id === compareSelectB.value);\n    if (!datasetA || !datasetB || datasetA.id === datasetB.id) {\n      return null;\n    }\n    return { datasetA, datasetB };\n  }\n\n  function renderDualView(view, { datasetA, datasetB }) {\n    viewContainer.classList.add(\"dual-view\");\n    if (!renderers.has(view)) {\n      renderers.set(view, createRenderer(view));\n    }\n    const renderer = renderers.get(view);\n    const panels = [];\n    [datasetA, datasetB].forEach((dataset) => {\n      const panel = document.createElement(\"div\");\n      panel.className = \"view-panel\";\n      const label = document.createElement(\"p\");\n      label.className = \"note\";\n      label.textContent = dataset.name;\n      panel.appendChild(label);\n      renderer(dataset.analysis, panel);\n      viewContainer.appendChild(panel);\n      panels.push(panel);\n    });\n    if (panels.length === 2 && view !== \"giocatrice\" && view !== \"capitano\") {\n      const legend = document.createElement(\"p\");\n      legend.className = \"note\";\n      legend.textContent = \"Le frecce nella vista B indicano la variazione rispetto ad A: verde per un miglioramento, rosso per un peggioramento. Le influenze sono confrontate per livello.\";\n      panels[1].insertBefore(legend, panels[1].children[1] || null);\n      highlightDifferences(panels[0], panels[1]);\n      syncDualScroll(panels[0], panels[1]);\n      compareVisualSummaries(panels[0], panels[1]);\n      let syncingControls = false;\n      panels.forEach((panel, index) => {\n        panel.addEventListener(\"click\", event => {\n          const button = event.target.closest(\".team-category-filters button\");\n          if (!button || syncingControls) return;\n          const matching = Array.from(panels[1 - index].querySelectorAll(\".team-category-filters button\"))\n            .find(candidate => candidate.textContent === button.textContent);\n          syncingControls = true;\n          if (matching && matching.getAttribute(\"aria-pressed\") !== \"true\") matching.click();\n          syncingControls = false;\n          refreshDualComparison();\n        });\n        panel.addEventListener(\"input\", event => {\n          if (!event.target.matches(\".top-questions-controls input\") || syncingControls) return;\n          const other = panels[1 - index].querySelector(\".top-questions-controls input\");\n          syncingControls = true;\n          if (other) {\n            other.value = event.target.value;\n            other.dispatchEvent(new Event(\"input\", { bubbles: true }));\n          }\n          syncingControls = false;\n          refreshDualComparison();\n        });\n      });\n    }\n  }\n\n  function refreshDualComparison() {\n    const panels = viewContainer.querySelectorAll(\":scope > .view-panel\");\n    if (panels.length !== 2) return;\n    panels[1].querySelectorAll(\".player-delta, .comparison-network-note\").forEach(el => el.remove());\n    highlightDifferences(panels[0], panels[1]);\n    compareVisualSummaries(panels[0], panels[1]);\n  }\n\n  function highlightDifferences(panelA, panelB) {\n    const tablesA = Array.from(panelA.querySelectorAll(\"table\"));\n    const tablesB = Array.from(panelB.querySelectorAll(\"table\"));\n    const count = Math.min(tablesA.length, tablesB.length);\n    for (let i = 0; i < count; i += 1) {\n      compareTables(tablesA[i], tablesB[i], panelB.querySelector(\"h2\")?.textContent || \"\");\n    }\n  }\n\n  function syncDualScroll(panelA, panelB) {\n    const wrapsA = Array.from(panelA.querySelectorAll(\".table-wrap\"));\n    const wrapsB = Array.from(panelB.querySelectorAll(\".table-wrap\"));\n    const count = Math.min(wrapsA.length, wrapsB.length);\n    for (let i = 0; i < count; i += 1) {\n      attachScrollSync(wrapsA[i], wrapsB[i]);\n    }\n  }\n\n  function attachScrollSync(elA, elB) {\n    const key = \"data-sync-attached\";\n    if (elA.getAttribute(key) && elB.getAttribute(key)) {\n      return;\n    }\n    let isSyncing = false;\n    const sync = (source, target) => {\n      if (isSyncing) {\n        return;\n      }\n      isSyncing = true;\n      target.scrollLeft = source.scrollLeft;\n      target.scrollTop = source.scrollTop;\n      requestAnimationFrame(() => {\n        isSyncing = false;\n      });\n    };\n    elA.addEventListener(\"scroll\", () => sync(elA, elB));\n    elB.addEventListener(\"scroll\", () => sync(elB, elA));\n    elA.setAttribute(key, \"true\");\n    elB.setAttribute(key, \"true\");\n  }\n\n  function comparisonValue(cell) {\n    if (!cell) return null;\n    const text = cell.textContent.trim().replace(\",\", \".\");\n    const levels = { assente: 0, bassa: 1, media: 2, alta: 3 };\n    if (Object.hasOwn(levels, text.toLowerCase())) return levels[text.toLowerCase()];\n    if (!/^-?\\d+(?:\\.\\d+)?%?$/.test(text)) return null;\n    return Number.parseFloat(text);\n  }\n\n  function lowerComparisonIsBetter(label, context = \"\") {\n    return /negativ|antagonism|non ricambiat|(?:^|\\s)[\u2212-](?:\\s|$|\\s*\\()/i.test(`${label} ${context}`);\n  }\n\n  function compareTables(tableA, tableB, context = \"\") {\n    const headersA = Array.from(tableA.querySelectorAll(\"thead tr:last-child th\"), cell => cell.textContent.trim());\n    const headersB = Array.from(tableB.querySelectorAll(\"thead tr:last-child th\"), cell => cell.textContent.trim());\n    const rowsA = new Map(Array.from(tableA.querySelectorAll(\"tbody tr, tfoot tr\"), row => [row.querySelector(\"th\")?.textContent.trim(), row]));\n    tableB.querySelectorAll(\"tbody tr, tfoot tr\").forEach(rowB => {\n      const rowA = rowsA.get(rowB.querySelector(\"th\")?.textContent.trim());\n      if (!rowA) return;\n      const cellsA = Array.from(rowA.querySelectorAll(\"td\"));\n      const cellsB = Array.from(rowB.querySelectorAll(\"td\"));\n      cellsB.forEach((cellB, index) => {\n        const header = headersB[index + 1] || \"\";\n        const oldIndex = headersA.length === headersB.length && headersA[index + 1] === header ? index : headersA.indexOf(header) - 1;\n        const cellA = cellsA[oldIndex];\n        const a = comparisonValue(cellA), b = comparisonValue(cellB);\n        if (a === null || b === null || a === b) return;\n        const ordinal = /^(assente|bassa|media|alta)$/i.test(cellB.textContent.trim());\n        const rowSign = header === \"Numero ricevute\" && cellsB[1]?.textContent.trim() === \"\u2212\" ? \"negativo\" : \"\";\n        playerComparisonDelta(cellB, b - a, lowerComparisonIsBetter(header, `${context} ${rowSign}`), ordinal);\n      });\n    });\n  }\n\n  function getTableDataRows(table) {\n    const rows = Array.from(table.querySelectorAll(\"tbody tr, tfoot tr\"));\n    return rows.map((row) => Array.from(row.querySelectorAll(\"td\")));\n  }\n\n  function parseCellValue(cell) {\n    if (!cell) {\n      return null;\n    }\n    if (cell.dataset && cell.dataset.rank) {\n      const rank = Number(cell.dataset.rank);\n      return Number.isFinite(rank) ? rank : null;\n    }\n    const text = cell.textContent;\n    if (!text) {\n      return null;\n    }\n    const cleaned = text.trim().replace(\",\", \".\");\n    if (cleaned === \"\u2014\") {\n      return null;\n    }\n    if (cleaned.endsWith(\"%\")) {\n      const num = Number.parseFloat(cleaned.slice(0, -1));\n      return Number.isFinite(num) ? num / 100 : null;\n    }\n    const value = Number.parseFloat(cleaned.replace(/[^0-9.-]/g, \"\"));\n    return Number.isFinite(value) ? value : null;\n  }\n\n  function markDiffCell(cell, delta) {\n    if (!Number.isFinite(delta) || delta === 0) {\n      return;\n    }\n    const arrow = document.createElement(\"span\");\n    arrow.className = delta > 0 ? \"diff-arrow diff-up\" : \"diff-arrow diff-down\";\n    arrow.textContent = delta > 0 ? \"\u25b2\" : \"\u25bc\";\n    cell.appendChild(arrow);\n  }\n\n  function renderMatrixSection(title, description, names, matrix, rowTotals, colTotals, totalLabel, colorConfig, includeTotalsRow, totalsRowLabel = \"Totali\") {\n    const section = document.createElement(\"div\");\n    const heading = document.createElement(\"h2\");\n    heading.textContent = title;\n    const note = document.createElement(\"p\");\n    note.className = \"note\";\n    note.textContent = description;\n    section.appendChild(heading);\n    section.appendChild(note);\n\n    const table = document.createElement(\"table\");\n    table.className = \"matrix-table\";\n    const thead = document.createElement(\"thead\");\n    const headerRow = document.createElement(\"tr\");\n\n    const firstTh = document.createElement(\"th\");\n    firstTh.innerHTML = \"Chi viene scelto \u2192<br>Chi sceglie \u2193\";\n    headerRow.appendChild(firstTh);\n\n    names.forEach((name) => {\n      const th = document.createElement(\"th\");\n      setHeaderText(th, name);\n      headerRow.appendChild(th);\n    });\n\n    const totalTh = document.createElement(\"th\");\n    setHeaderText(totalTh, totalLabel);\n    totalTh.classList.add(\"sticky-right\");\n    headerRow.appendChild(totalTh);\n\n    thead.appendChild(headerRow);\n    table.appendChild(thead);\n\n    const tbody = document.createElement(\"tbody\");\n    const minMax = getMinMaxConfig(matrix, rowTotals, colTotals, colorConfig);\n    matrix.forEach((row, i) => {\n      const tr = document.createElement(\"tr\");\n      const rowHeader = document.createElement(\"th\");\n      rowHeader.textContent = names[i];\n      tr.appendChild(rowHeader);\n\n      row.forEach((cell) => {\n        const td = document.createElement(\"td\");\n        td.textContent = cell;\n        if (colorConfig?.matrix) {\n          const range = minMax.matrix;\n          applyHeatmap(td, cell, range.min, range.max, colorConfig.matrix.palette);\n        }\n        tr.appendChild(td);\n      });\n\n      const total = document.createElement(\"td\");\n      total.textContent = rowTotals[i];\n      total.classList.add(\"sticky-right\");\n      if (colorConfig?.totals) {\n        const range = minMax.totals;\n        applyHeatmap(total, rowTotals[i], range.min, range.max, colorConfig.totals.palette);\n      }\n      tr.appendChild(total);\n\n      tbody.appendChild(tr);\n    });\n    table.appendChild(tbody);\n\n    if (includeTotalsRow && colTotals) {\n      const tfoot = document.createElement(\"tfoot\");\n      const tr = document.createElement(\"tr\");\n      const label = document.createElement(\"th\");\n      label.textContent = totalsRowLabel;\n      tr.appendChild(label);\n\n      colTotals.forEach((value) => {\n        const td = document.createElement(\"td\");\n        td.textContent = value;\n        if (colorConfig?.totals) {\n          const range = minMax.totals;\n          applyHeatmap(td, value, range.min, range.max, colorConfig.totals.palette);\n        }\n        tr.appendChild(td);\n      });\n\n      const total = document.createElement(\"td\");\n      total.textContent = colTotals.reduce((acc, value) => acc + value, 0);\n      total.classList.add(\"sticky-right\");\n      tr.appendChild(total);\n\n      tfoot.appendChild(tr);\n      table.appendChild(tfoot);\n    }\n\n    const wrapper = document.createElement(\"div\");\n    wrapper.className = \"table-wrap\";\n    wrapper.appendChild(table);\n    section.appendChild(wrapper);\n\n    return section;\n  }\n\n  function renderReciprociSection(title, description, names, matrix, colorConfig) {\n    const section = document.createElement(\"div\");\n    const heading = document.createElement(\"h2\");\n    heading.textContent = title;\n    const note = document.createElement(\"p\");\n    note.className = \"note\";\n    note.textContent = description;\n    section.appendChild(heading);\n    section.appendChild(note);\n\n    const table = document.createElement(\"table\");\n    table.className = \"matrix-table\";\n    const thead = document.createElement(\"thead\");\n    const headerRow = document.createElement(\"tr\");\n    const firstTh = document.createElement(\"th\");\n    firstTh.innerHTML = \"Chi viene scelto \u2192<br>Chi sceglie \u2193\";\n    headerRow.appendChild(firstTh);\n\n    names.forEach((name) => {\n      const th = document.createElement(\"th\");\n      setHeaderText(th, name);\n      headerRow.appendChild(th);\n    });\n\n    const totalTh = document.createElement(\"th\");\n    setHeaderText(totalTh, \"Totale reciprocit\u00e0\");\n    totalTh.classList.add(\"sticky-right\");\n    headerRow.appendChild(totalTh);\n\n    const idxTh = document.createElement(\"th\");\n    setHeaderText(idxTh, \"Indice reciprocit\u00e0\");\n    headerRow.appendChild(idxTh);\n\n    thead.appendChild(headerRow);\n    table.appendChild(thead);\n\n    const tbody = document.createElement(\"tbody\");\n    const rowTotals = sumRows(matrix);\n    const colTotals = sumColumns(matrix);\n    const reciprocalIndex = rowTotals.map((total, idx) => {\n      const denom = matrix.length - 1;\n      return denom > 0 ? total / denom : 0;\n    });\n\n    const minMax = getMinMaxConfig(matrix, rowTotals, colTotals, colorConfig);\n    matrix.forEach((row, i) => {\n      const tr = document.createElement(\"tr\");\n      const rowHeader = document.createElement(\"th\");\n      rowHeader.textContent = names[i];\n      tr.appendChild(rowHeader);\n\n      row.forEach((cell) => {\n        const td = document.createElement(\"td\");\n        td.textContent = cell;\n        if (colorConfig?.matrix) {\n          const range = minMax.matrix;\n          applyHeatmap(td, cell, range.min, range.max, colorConfig.matrix.palette);\n        }\n        tr.appendChild(td);\n      });\n\n      const total = document.createElement(\"td\");\n      total.textContent = rowTotals[i];\n      total.classList.add(\"sticky-right\");\n      if (colorConfig?.totals) {\n        const range = minMax.totals;\n        applyHeatmap(total, rowTotals[i], range.min, range.max, colorConfig.totals.palette);\n      }\n      tr.appendChild(total);\n\n      const idxCell = document.createElement(\"td\");\n      idxCell.textContent = formatPercent(reciprocalIndex[i]);\n      tr.appendChild(idxCell);\n\n      tbody.appendChild(tr);\n    });\n\n    table.appendChild(tbody);\n\n    const tfoot = document.createElement(\"tfoot\");\n    const tr = document.createElement(\"tr\");\n    const label = document.createElement(\"th\");\n    label.textContent = \"Totali\";\n    tr.appendChild(label);\n\n    colTotals.forEach((value) => {\n      const td = document.createElement(\"td\");\n      td.textContent = value;\n      if (colorConfig?.totals) {\n        const range = minMax.totals;\n        applyHeatmap(td, value, range.min, range.max, colorConfig.totals.palette);\n      }\n      tr.appendChild(td);\n    });\n\n    const totalSum = rowTotals.reduce((acc, value) => acc + value, 0);\n    const totalCell = document.createElement(\"td\");\n    totalCell.textContent = totalSum;\n    totalCell.classList.add(\"sticky-right\");\n    tr.appendChild(totalCell);\n\n    const avgIdx = reciprocalIndex.reduce((acc, value) => acc + value, 0) / reciprocalIndex.length;\n    const avgCell = document.createElement(\"td\");\n    avgCell.textContent = formatPercent(avgIdx);\n    tr.appendChild(avgCell);\n\n    tfoot.appendChild(tr);\n    table.appendChild(tfoot);\n\n    const wrapper = document.createElement(\"div\");\n    wrapper.className = \"table-wrap\";\n    wrapper.appendChild(table);\n    section.appendChild(wrapper);\n\n    return section;\n  }\n\n  function setHeaderText(cell, text) {\n    const value = text == null ? \"\" : String(text);\n    const words = value.trim().split(/\\s+/).filter(Boolean);\n    cell.textContent = \"\";\n    if (words.length <= 1) {\n      cell.textContent = value;\n      return;\n    }\n    const lines = [];\n    words.forEach((word) => {\n      if (!lines.length) {\n        lines.push(word);\n        return;\n      }\n      if (word.length <= 1) {\n        lines[lines.length - 1] = `${lines[lines.length - 1]} ${word}`;\n        return;\n      }\n      lines.push(word);\n    });\n    lines.forEach((line) => {\n      const span = document.createElement(\"span\");\n      span.textContent = line;\n      span.style.display = \"block\";\n      cell.appendChild(span);\n    });\n  }\n\n  async function buildStaticHtml(dataset) {\n    const baseHtml = document.documentElement.outerHTML;\n    const [styles, appJs] = await Promise.all([\n      getAssetText(\"styles.css\", \".css\", \"Seleziona styles.css\"),\n      getAssetText(\"app.js\", \".js\", \"Seleziona app.js\")\n    ]);\n\n    const exportedDatasets = datasets.length ? datasets : [dataset];\n    const state = {\n      currentDatasetId,\n      compareA: compareSelectA?.value || null,\n      compareB: compareSelectB?.value || null\n    };\n    const activeView = getActiveView() || restoreView() || \"responses\";\n    const baseOrder = [\n      state.compareA,\n      state.compareB,\n      ...exportedDatasets.map((entry) => entry.id)\n    ].filter(Boolean);\n    const exportOrder = Array.from(new Set(baseOrder));\n\n    const datasetsJson = escapeScriptTag(JSON.stringify(exportedDatasets.map((entry) => ({\n      id: entry.id,\n      name: entry.name,\n      csv: entry.csv\n    }))));\n    const exportOrderJson = escapeScriptTag(JSON.stringify(exportOrder));\n    const stateJson = escapeScriptTag(JSON.stringify(state));\n    const viewJson = escapeScriptTag(JSON.stringify(activeView));\n\n    const preload = `\n      window.TEAMWEAVE_DISABLE_SW = true;\n      window.TEAMWEAVE_EXPORT_MODE = true;\n      window.TEAMWEAVE_EXPORT_ORDER = ${exportOrderJson};\n      (function() {\n        const datasets = ${datasetsJson};\n        const state = ${stateJson};\n        const view = ${viewJson};\n        localStorage.setItem(${JSON.stringify(DATASETS_KEY)}, JSON.stringify(datasets));\n        localStorage.setItem(${JSON.stringify(DATASET_STATE_KEY)}, JSON.stringify(state));\n        localStorage.setItem(${JSON.stringify(VIEW_KEY)}, view);\n      })();\n    `;\n\n    const safeAppJs = escapeScriptTag(appJs);\n    const inlineScript = `<script>${preload}\\n${safeAppJs}</script>`;\n    const inlineStyles = `<style>\\n${styles}\\n</style>`;\n\n    const manifestPattern = new RegExp(\"<link[^>]*manifest\\\\.json[^>]*>\", \"i\");\n    const stylesPattern = new RegExp(\"<link[^>]*styles\\\\.css[^>]*>\", \"i\");\n    const scriptPattern = new RegExp(\"<script[^>]*app\\\\.js[^>]*><\" + \"/script>\", \"i\");\n\n    let html = `<!doctype html>\\n${baseHtml}`\n      .replace(manifestPattern, \"\")\n      .replace(stylesPattern, inlineStyles)\n      .replace(scriptPattern, inlineScript);\n\n    if (!html.includes(inlineScript)) {\n      html = html.replace(\"</body>\", `${inlineScript}\\n</body>`);\n    }\n    if (!html.includes(inlineStyles)) {\n      html = html.replace(\"</head>\", `${inlineStyles}\\n</head>`);\n    }\n\n    return html;\n  }\n\n  async function getAssetText(url, accept, label) {\n    try {\n      const response = await fetch(url, { cache: \"no-store\" });\n      if (response.ok) {\n        return await response.text();\n      }\n    } catch (error) {\n      // Fallback to inline content for blocked fetch.\n    }\n    if (url.endsWith(\"styles.css\") && INLINE_STYLES !== \"__INLINE_STYLES__\") {\n      return INLINE_STYLES;\n    }\n    if (url.endsWith(\"app.js\") && INLINE_APP !== \"__INLINE_APP__\") {\n      return INLINE_APP;\n    }\n    throw new Error(`Impossibile recuperare: ${label}`);\n  }\n\n  function escapeScriptTag(value) {\n    const pattern = new RegExp(\"<\" + \"/script\", \"gi\");\n    return String(value || \"\").replace(pattern, \"<\\\\/script\");\n  }\n\n  function escapeHtml(value) {\n    return String(value || \"\")\n      .replace(/&/g, \"&amp;\")\n      .replace(/</g, \"&lt;\")\n      .replace(/>/g, \"&gt;\")\n      .replace(/\"/g, \"&quot;\")\n      .replace(/'/g, \"&#39;\");\n  }\n\n  function renderSummarySection(analysis) {\n    const section = document.createElement(\"div\");\n    const heading = document.createElement(\"h2\");\n    heading.textContent = \"Dati riassuntivi\";\n    section.appendChild(heading);\n\n    const note = document.createElement(\"p\");\n    note.className = \"note\";\n    note.textContent = \"Indicatori principali per atleta + classificazione automatica.\";\n    section.appendChild(note);\n\n    const table = document.createElement(\"table\");\n    table.className = \"matrix-table\";\n\n    const thead = document.createElement(\"thead\");\n    const row1 = document.createElement(\"tr\");\n    [\n      \"Atleta\",\n      \"Scelte ricevute + (Tecniche)\",\n      \"Scelte ricevute + (Attitudinali)\",\n      \"Scelte ricevute + (Sociali)\",\n      \"Scelte ricevute + (Totali)\",\n      \"Scelte ricevute - (Tecniche)\",\n      \"Scelte ricevute - (Attitudinali)\",\n      \"Scelte ricevute - (Sociali)\",\n      \"Scelte ricevute - (Totali)\",\n      \"Scelte date +\",\n      \"Scelte date -\",\n      \"Reciproci +\",\n      \"Reciproci -\",\n      \"Forza legami\",\n      \"Forza antagonismo\",\n      \"Positive date e non ricambiate\",\n      \"Positive ricevute e non ricambiate\"\n    ].forEach((label) => {\n      const th = document.createElement(\"th\");\n      setHeaderText(th, label);\n      row1.appendChild(th);\n    });\n    thead.appendChild(row1);\n    table.appendChild(thead);\n\n    const tbody = document.createElement(\"tbody\");\n    analysis.summaryRows.forEach((row) => {\n      const tr = document.createElement(\"tr\");\n      const cells = [\n        row.name,\n        row.positiveReceived.Tecniche,\n        row.positiveReceived.Attitudinali,\n        row.positiveReceived.Sociali,\n        row.positiveReceived.Totali,\n        row.negativeReceived.Tecniche,\n        row.negativeReceived.Attitudinali,\n        row.negativeReceived.Sociali,\n        row.negativeReceived.Totali,\n        row.positiveGiven,\n        row.negativeGiven,\n        row.reciprociPos,\n        row.reciprociNeg,\n        row.forzaLegami,\n        row.forzaAntagonismo,\n        row.nonRicambiateDate,\n        row.nonRicambiateRicevute\n      ];\n\n      cells.forEach((value, index) => {\n        const cell = index === 0 ? document.createElement(\"th\") : document.createElement(\"td\");\n        cell.textContent = value;\n        tr.appendChild(cell);\n      });\n      tbody.appendChild(tr);\n    });\n    table.appendChild(tbody);\n\n    const tfoot = document.createElement(\"tfoot\");\n    const tr = document.createElement(\"tr\");\n    const averageLabel = document.createElement(\"th\");\n    averageLabel.textContent = \"Media di squadra\";\n    tr.appendChild(averageLabel);\n\n    const avgCells = [\n      analysis.averages.positiveReceivedTecniche,\n      analysis.averages.positiveReceivedAttitudinali,\n      analysis.averages.positiveReceivedSociali,\n      analysis.averages.positiveReceivedTotal,\n      analysis.averages.negativeReceivedTecniche,\n      analysis.averages.negativeReceivedAttitudinali,\n      analysis.averages.negativeReceivedSociali,\n      analysis.averages.negativeReceivedTotal,\n      analysis.averages.positiveGiven,\n      analysis.averages.negativeGiven,\n      analysis.averages.reciprociPos,\n      analysis.averages.reciprociNeg,\n      analysis.averages.forzaLegami,\n      analysis.averages.forzaAntagonismo,\n      analysis.averages.nonRicambiateDate,\n      analysis.averages.nonRicambiateRicevute\n    ];\n\n    avgCells.forEach((value) => {\n      const td = document.createElement(\"td\");\n      td.textContent = formatNumber(value);\n      tr.appendChild(td);\n    });\n\n    tfoot.appendChild(tr);\n    table.appendChild(tfoot);\n\n    const wrapper = document.createElement(\"div\");\n    wrapper.className = \"table-wrap\";\n    wrapper.appendChild(table);\n    section.appendChild(wrapper);\n\n    applySummaryColors(table, analysis);\n\n    const classHeading = document.createElement(\"h3\");\n    classHeading.textContent = \"Classificazione\";\n    classHeading.style.marginTop = \"2rem\";\n    section.appendChild(classHeading);\n\n    const classNote = document.createElement(\"p\");\n    classNote.className = \"note\";\n    classNote.textContent = \"Le influenze per categoria sono confrontate con la rispettiva media di squadra: alta dalla media in su, media da met\u00e0 media, bassa sotto met\u00e0 media. Assente indica che non ci sono scelte di quel segno nella categoria. Le etichette descrivono le percezioni espresse nelle risposte; l\u2019ambito attitudinale comprende anche fiducia e leadership, oltre all\u2019impegno.\";\n    section.appendChild(classNote);\n\n    const classTable = document.createElement(\"table\");\n    classTable.className = \"matrix-table\";\n    const classHead = document.createElement(\"thead\");\n    const classRow = document.createElement(\"tr\");\n    [\n      \"Atleta\", \"Influenza positiva (Totale)\", \"Influenza negativa (Totale)\",\n      ...CATEGORIES.flatMap((category) => [`Influenza positiva (${category})`, `Influenza negativa (${category})`]),\n      \"Equilibrio relazionale\", \"Etichetta sintetica\"\n    ].forEach((label) => {\n      const th = document.createElement(\"th\");\n      setHeaderText(th, label);\n      classRow.appendChild(th);\n    });\n    classHead.appendChild(classRow);\n    classTable.appendChild(classHead);\n\n    const classBody = document.createElement(\"tbody\");\n    const influenceRank = { Bassa: 1, Media: 2, Alta: 3 };\n    const equilibrioRank = { Ignorata: 1, Bilanciata: 2, Selettiva: 3 };\n    analysis.classifications.forEach((row) => {\n      const tr = document.createElement(\"tr\");\n      const cells = [\n        { value: row.name },\n        { value: row.inflPos, mode: \"positive\" },\n        { value: row.inflNeg, mode: \"negative\" },\n        ...CATEGORIES.flatMap((category) => [\n          { value: row.byCategory[category].inflPos, mode: \"positive\" },\n          { value: row.byCategory[category].inflNeg, mode: \"negative\" }\n        ]),\n        { value: row.equilibrio, mode: \"balance\" },\n        { value: row.label, mode: \"label\" }\n      ];\n      cells.forEach(({ value, mode }, idx) => {\n        const cell = idx === 0 ? document.createElement(\"th\") : document.createElement(\"td\");\n        cell.textContent = value;\n        if (mode === \"positive\" || mode === \"negative\") {\n          applyLabelFill(cell, value, mode);\n          cell.dataset.rank = influenceRank[value] || 0;\n        } else if (mode === \"balance\") {\n          applyEquilibrioFill(cell, value);\n          cell.dataset.rank = equilibrioRank[value] || 0;\n        } else if (mode === \"label\") {\n          cell.classList.add(\"classification-label\");\n        }\n        tr.appendChild(cell);\n      });\n      classBody.appendChild(tr);\n    });\n    classTable.appendChild(classBody);\n\n    const classWrap = document.createElement(\"div\");\n    classWrap.className = \"table-wrap classification-wrap\";\n    classWrap.appendChild(classTable);\n    section.appendChild(classWrap);\n\n    return section;\n  }\n\n  function renderCompareSection() {\n    const section = document.createElement(\"div\");\n    const heading = document.createElement(\"h2\");\n    heading.textContent = \"Confronto test\";\n    section.appendChild(heading);\n\n    const note = document.createElement(\"p\");\n    note.className = \"note\";\n    note.textContent = \"Le differenze sono calcolate come B - A.\";\n    section.appendChild(note);\n\n    if (datasets.length < 2) {\n      const empty = document.createElement(\"p\");\n      empty.textContent = \"Carica almeno due dataset per vedere il confronto.\";\n      section.appendChild(empty);\n      return section;\n    }\n\n    const datasetA = datasets.find((dataset) => dataset.id === compareSelectA.value);\n    const datasetB = datasets.find((dataset) => dataset.id === compareSelectB.value);\n    if (!datasetA || !datasetB) {\n      const empty = document.createElement(\"p\");\n      empty.textContent = \"Seleziona due dataset validi.\";\n      section.appendChild(empty);\n      return section;\n    }\n\n    const title = document.createElement(\"p\");\n    title.className = \"note\";\n    title.textContent = `A: ${datasetA.name} | B: ${datasetB.name}`;\n    section.appendChild(title);\n\n    const summaryTable = document.createElement(\"table\");\n    summaryTable.className = \"matrix-table\";\n    const summaryHead = document.createElement(\"thead\");\n    const summaryRow = document.createElement(\"tr\");\n    [\"Metrica\", \"A\", \"B\", \"Delta\"].forEach((label) => {\n      const th = document.createElement(\"th\");\n      setHeaderText(th, label);\n      summaryRow.appendChild(th);\n    });\n    summaryHead.appendChild(summaryRow);\n    summaryTable.appendChild(summaryHead);\n\n    const summaryBody = document.createElement(\"tbody\");\n    const summaryMetrics = [\n      {\n        label: \"Risposte\",\n        get: (analysis) => analysis.rows.length,\n        polarity: \"neutral\"\n      },\n      {\n        label: \"Atlete\",\n        get: (analysis) => analysis.names.length,\n        polarity: \"neutral\"\n      },\n      {\n        label: \"Indice reciprocita +\",\n        get: (analysis) => computeReciprocityIndex(analysis.matrices.reciprociPos),\n        polarity: \"higher\"\n      },\n      {\n        label: \"Indice reciprocita -\",\n        get: (analysis) => computeReciprocityIndex(analysis.matrices.reciprociNeg),\n        polarity: \"lower\"\n      }\n    ];\n\n    summaryMetrics.forEach((metric) => {\n      const tr = document.createElement(\"tr\");\n      const label = document.createElement(\"th\");\n      label.textContent = metric.label;\n      tr.appendChild(label);\n      const aValue = metric.get(datasetA.analysis);\n      const bValue = metric.get(datasetB.analysis);\n      const delta = Number(bValue) - Number(aValue);\n      const cells = [formatCompareValue(aValue), formatCompareValue(bValue), formatCompareDelta(delta, metric.label)];\n      cells.forEach((value, idx) => {\n        const td = document.createElement(\"td\");\n        td.textContent = value;\n        if (idx === 2) {\n          applyDeltaClass(td, delta, metric.polarity);\n        }\n        tr.appendChild(td);\n      });\n      summaryBody.appendChild(tr);\n    });\n    summaryTable.appendChild(summaryBody);\n\n    const summaryWrap = document.createElement(\"div\");\n    summaryWrap.className = \"table-wrap\";\n    summaryWrap.appendChild(summaryTable);\n    section.appendChild(summaryWrap);\n\n    const detailHeading = document.createElement(\"h3\");\n    detailHeading.textContent = \"Differenze per atleta\";\n    detailHeading.style.marginTop = \"2rem\";\n    section.appendChild(detailHeading);\n\n    const compareTable = document.createElement(\"table\");\n    compareTable.className = \"matrix-table\";\n    const head = document.createElement(\"thead\");\n    const headerRow = document.createElement(\"tr\");\n    [\n      \"Atleta\",\n      \"Delta scelte ricevute + (Totali)\",\n      \"Delta scelte ricevute - (Totali)\",\n      \"Delta reciproci +\",\n      \"Delta reciproci -\",\n      \"Delta positive ricevute non ricambiate\",\n      \"Delta positive date non ricambiate\"\n    ].forEach((label) => {\n      const th = document.createElement(\"th\");\n      setHeaderText(th, label);\n      headerRow.appendChild(th);\n    });\n    head.appendChild(headerRow);\n    compareTable.appendChild(head);\n\n    const body = document.createElement(\"tbody\");\n    const mapA = buildSummaryMap(datasetA.analysis.summaryRows);\n    const mapB = buildSummaryMap(datasetB.analysis.summaryRows);\n    const allNames = Array.from(\n      new Set([...datasetA.analysis.names, ...datasetB.analysis.names].map((name) => normalizeName(name)))\n    );\n    const nameLookup = new Map();\n    datasetA.analysis.names.forEach((name) => nameLookup.set(normalizeName(name), name));\n    datasetB.analysis.names.forEach((name) => {\n      if (!nameLookup.has(normalizeName(name))) {\n        nameLookup.set(normalizeName(name), name);\n      }\n    });\n    allNames.forEach((key) => {\n      const rowA = mapA.get(key);\n      const rowB = mapB.get(key);\n      const tr = document.createElement(\"tr\");\n      const nameCell = document.createElement(\"th\");\n      nameCell.textContent = nameLookup.get(key) || key;\n      tr.appendChild(nameCell);\n      const metrics = [\n        { value: diffValue(rowA?.positiveReceived?.Totali, rowB?.positiveReceived?.Totali), polarity: \"higher\" },\n        { value: diffValue(rowA?.negativeReceived?.Totali, rowB?.negativeReceived?.Totali), polarity: \"lower\" },\n        { value: diffValue(rowA?.reciprociPos, rowB?.reciprociPos), polarity: \"higher\" },\n        { value: diffValue(rowA?.reciprociNeg, rowB?.reciprociNeg), polarity: \"lower\" },\n        { value: diffValue(rowA?.nonRicambiateRicevute, rowB?.nonRicambiateRicevute), polarity: \"lower\" },\n        { value: diffValue(rowA?.nonRicambiateDate, rowB?.nonRicambiateDate), polarity: \"lower\" }\n      ];\n      metrics.forEach((metric) => {\n        const td = document.createElement(\"td\");\n        td.textContent = formatCompareDelta(metric.value);\n        applyDeltaClass(td, metric.value, metric.polarity);\n        tr.appendChild(td);\n      });\n      body.appendChild(tr);\n    });\n    compareTable.appendChild(body);\n\n    const compareWrap = document.createElement(\"div\");\n    compareWrap.className = \"table-wrap\";\n    compareWrap.appendChild(compareTable);\n    section.appendChild(compareWrap);\n\n    return section;\n  }\n\n  function buildSummaryMap(rows) {\n    const map = new Map();\n    rows.forEach((row) => {\n      map.set(normalizeName(row.name), row);\n    });\n    return map;\n  }\n\n  function diffValue(valueA, valueB) {\n    if (!Number.isFinite(valueA) || !Number.isFinite(valueB)) {\n      return null;\n    }\n    return valueB - valueA;\n  }\n\n  function formatCompareValue(value) {\n    if (!Number.isFinite(value)) {\n      return \"\u2014\";\n    }\n    if (value % 1 !== 0 && value <= 1) {\n      return formatPercent(value);\n    }\n    return formatNumber(value);\n  }\n\n  function formatCompareDelta(value, label) {\n    if (!Number.isFinite(value)) {\n      return \"\u2014\";\n    }\n    const sign = value > 0 ? \"+\" : \"\";\n    if (label && label.includes(\"Indice\")) {\n      return `${sign}${formatPercent(value)}`;\n    }\n    return `${sign}${formatNumber(value)}`;\n  }\n\n  function applyDeltaClass(cell, value, polarity) {\n    if (!Number.isFinite(value) || value === 0 || polarity === \"neutral\") {\n      return;\n    }\n    const isPositive = value > 0;\n    if (polarity === \"higher\") {\n      cell.classList.add(isPositive ? \"delta-good\" : \"delta-bad\");\n      return;\n    }\n    if (polarity === \"lower\") {\n      cell.classList.add(isPositive ? \"delta-bad\" : \"delta-good\");\n    }\n  }\n\n  function analyzeCaptainPairs(analysis) {\n    const positive = buildReciprociMatrix(analysis.matrices.leadershipPos);\n    const influenceRanks = { Assente: 0, Bassa: 1, Media: 2, Alta: 3 };\n    const profiles = analysis.classifications.map((row) => ({\n      attitude: influenceRanks[row.byCategory.Attitudinali.inflPos] || 0,\n      social: influenceRanks[row.byCategory.Sociali.inflPos] || 0\n    }));\n    const pairs = [];\n    for (let first = 0; first < analysis.names.length; first += 1) {\n      for (let second = first + 1; second < analysis.names.length; second += 1) {\n        const onlyFirst = [], onlySecond = [], shared = [], uncovered = [];\n        analysis.names.forEach((name, index) => {\n          if (index === first || index === second) return;\n          const fromFirst = positive[first][index] > 0;\n          const fromSecond = positive[second][index] > 0;\n          if (fromFirst && fromSecond) shared.push(index);\n          else if (fromFirst) onlyFirst.push(index);\n          else if (fromSecond) onlySecond.push(index);\n          else uncovered.push(index);\n        });\n        const covered = onlyFirst.length + onlySecond.length + shared.length;\n        pairs.push({\n          first, second, onlyFirst, onlySecond, shared, uncovered, covered,\n          totalPeers: Math.max(0, analysis.names.length - 2),\n          degreeFirst: onlyFirst.length + shared.length, degreeSecond: onlySecond.length + shared.length,\n          attitudeFloor: Math.min(profiles[first].attitude, profiles[second].attitude),\n          socialFloor: Math.min(profiles[first].social, profiles[second].social),\n          profileSum: profiles[first].attitude + profiles[second].attitude + profiles[first].social + profiles[second].social,\n        });\n      }\n    }\n    return pairs;\n  }\n\n  function rankCaptainPairs(pairs) {\n    return [...pairs].sort((a, b) => b.attitudeFloor - a.attitudeFloor\n      || b.socialFloor - a.socialFloor\n      || b.profileSum - a.profileSum\n      || b.covered - a.covered);\n  }\n\n  function renderCaptainPairSection(analysis) {\n    const section = document.createElement(\"div\");\n    section.className = \"captain-section\";\n    const addText = (parent, tag, text, className) => {\n      const element = document.createElement(tag);\n      element.textContent = text;\n      if (className) element.className = className;\n      parent.appendChild(element);\n      return element;\n    };\n    addText(section, \"h2\", \"Capitano e vicecapitano\");\n    addText(section, \"p\", \"Prima il profilo positivo attitudinale e sociale di entrambe le candidate, poi la copertura delle compagne attraverso reciproci positivi. Le scelte tecniche sono escluse da questa analisi.\", \"note\");\n    const pairs = analyzeCaptainPairs(analysis);\n    if (!pairs.length) {\n      addText(section, \"p\", \"Servono almeno due giocatrici per confrontare le coppie.\", \"note\");\n      return section;\n    }\n    const controls = document.createElement(\"div\");\n    controls.className = \"captain-controls\";\n    section.appendChild(controls);\n    const makeSelect = (label, options) => {\n      const control = document.createElement(\"label\");\n      control.className = \"player-control\";\n      control.appendChild(document.createTextNode(label));\n      const select = document.createElement(\"select\");\n      options.forEach(([value, text]) => select.add(new Option(text, value)));\n      control.appendChild(select);\n      controls.appendChild(control);\n      return select;\n    };\n    const options = analysis.names.map((name, index) => [String(index), name]);\n    const captain = makeSelect(\"Capitano\", options);\n    const deputy = makeSelect(\"Vicecapitano\", options);\n    const best = rankCaptainPairs(pairs)[0];\n    captain.value = String(best.first);\n    deputy.value = String(best.second);\n    const swap = document.createElement(\"button\");\n    swap.type = \"button\";\n    swap.textContent = \"Inverti i ruoli\";\n    controls.appendChild(swap);\n    addText(section, \"p\", \"Copertura: altre compagne raggiunte almeno da una candidata, senza duplicati. Si usano solo i reciproci sociali e attitudinali; il rapporto tra capitano e vice non conta nella copertura n\u00e9 come criterio di scelta.\", \"note\");\n    addText(section, \"p\", \"Primo criterio: si confronta il livello positivo attitudinale pi\u00f9 basso della coppia, poi quello sociale pi\u00f9 basso, infine la somma dei quattro livelli (Assente = 0, Bassa = 1, Media = 2, Alta = 3). Cos\u00ec una candidata forte non compensa un livello debole dell\u2019altra. Secondo criterio, a parit\u00e0 di profilo: copertura senza duplicati. A parit\u00e0 di profilo e copertura le coppie sono equivalenti, senza altri criteri di spareggio. I ruoli restano a tua scelta e non modificano il punteggio.\", \"note\");\n    const recommendation = addText(section, \"p\", \"\", \"captain-recommendation\");\n    const detail = document.createElement(\"div\");\n    section.appendChild(detail);\n    addText(section, \"h3\", \"Classifica delle coppie\");\n    const ranking = document.createElement(\"div\");\n    section.appendChild(ranking);\n    const renderDetail = () => {\n      const first = Number(captain.value), second = Number(deputy.value);\n      Array.from(captain.options).forEach((option) => { option.disabled = Number(option.value) === second; });\n      Array.from(deputy.options).forEach((option) => { option.disabled = Number(option.value) === first; });\n      const pair = pairs.find((item) => item.first === Math.min(first, second) && item.second === Math.max(first, second));\n      detail.replaceChildren();\n      if (!pair) return;\n      addText(detail, \"h3\", `${analysis.names[first]} \u00b7 ${analysis.names[second]}`);\n      const stats = document.createElement(\"div\");\n      stats.className = \"player-stats\";\n      [\n        [\"Minimo attitudinale +\", [\"Assente\", \"Bassa\", \"Media\", \"Alta\"][pair.attitudeFloor]],\n        [\"Minimo sociale +\", [\"Assente\", \"Bassa\", \"Media\", \"Alta\"][pair.socialFloor]],\n        [\"Compagne coperte\", `${pair.covered} / ${pair.totalPeers}`],\n        [\"Copertura\", pair.totalPeers ? formatPercent(pair.covered / pair.totalPeers) : \"Non applicabile\"],\n        [\"Compagne in comune\", pair.shared.length],\n        [\"Compagne non coperte\", pair.uncovered.length]\n      ].forEach(([label, value]) => {\n        const card = document.createElement(\"div\");\n        addText(card, \"span\", label);\n        addText(card, \"strong\", String(value));\n        stats.appendChild(card);\n      });\n      detail.appendChild(stats);\n      const onlyCaptain = first === pair.first ? pair.onlyFirst : pair.onlySecond;\n      const onlyDeputy = first === pair.first ? pair.onlySecond : pair.onlyFirst;\n      const groups = [\n        [`Solo ${analysis.names[first]}`, onlyCaptain, \"captain-only\"],\n        [`Entrambe`, pair.shared, \"captain-shared\"],\n        [`Solo ${analysis.names[second]}`, onlyDeputy, \"deputy-only\"],\n        [\"Non coperte\", pair.uncovered, \"captain-uncovered\"]\n      ];\n      addText(detail, \"h4\", \"Come si distribuisce la copertura\");\n      const chart = document.createElement(\"div\");\n      chart.className = \"captain-coverage\";\n      chart.setAttribute(\"role\", \"img\");\n      chart.setAttribute(\"aria-label\", groups.map(([label, members]) => `${label}: ${members.length}`).join(\"; \"));\n      groups.forEach(([label, members, className]) => {\n        if (!members.length) return;\n        const segment = document.createElement(\"div\");\n        segment.className = className;\n        segment.style.flexGrow = members.length;\n        segment.title = `${label}: ${members.length}`;\n        segment.textContent = String(members.length);\n        chart.appendChild(segment);\n      });\n      if (pair.totalPeers) detail.appendChild(chart);\n      else addText(detail, \"p\", \"Non ci sono altre compagne su cui calcolare la copertura.\", \"note\");\n      const groupList = document.createElement(\"div\");\n      groupList.className = \"captain-groups\";\n      groups.forEach(([label, members, className]) => {\n        const card = document.createElement(\"div\");\n        card.className = className;\n        addText(card, \"h4\", `${label} (${members.length})`);\n        addText(card, \"p\", members.map((index) => analysis.names[index]).join(\", \") || \"Nessuna\");\n        groupList.appendChild(card);\n      });\n      detail.appendChild(groupList);\n      addText(detail, \"h4\", \"Indicatori per assegnare i ruoli\");\n      detail.appendChild(renderPlayerTable(\n        [\"Giocatrice\", \"Ruolo scelto\", \"Influenza attitudinale +\", \"Influenza sociale +\", \"Altre compagne coperte\", \"Attitudinali ricevute +\", \"Attitudinali ricevute \u2212\", \"Sociali ricevute +\", \"Sociali ricevute \u2212\", \"Profilo attitudinale\"],\n        [first, second].map((index, position) => {\n          const row = analysis.summaryRows[index];\n          return [analysis.names[index], position ? \"Vicecapitano\" : \"Capitano\", analysis.classifications[index].byCategory.Attitudinali.inflPos, analysis.classifications[index].byCategory.Sociali.inflPos, index === pair.first ? pair.degreeFirst : pair.degreeSecond, row.positiveReceived.Attitudinali, row.negativeReceived.Attitudinali, row.positiveReceived.Sociali, row.negativeReceived.Sociali, analysis.classifications[index].byCategory.Attitudinali.label];\n        })\n      ));\n      Array.from(ranking.querySelectorAll(\"tbody tr\")).forEach((row) => {\n        const active = row.dataset.pair === `${pair.first}-${pair.second}`;\n        row.classList.toggle(\"captain-selected\", active);\n        row.querySelector(\"button\")?.setAttribute(\"aria-pressed\", String(active));\n      });\n    };\n    const renderRanking = () => {\n      const ordered = rankCaptainPairs(pairs);\n      const top = ordered[0];\n      const tied = ordered.filter((pair) => pair.attitudeFloor === top.attitudeFloor\n        && pair.socialFloor === top.socialFloor && pair.profileSum === top.profileSum && pair.covered === top.covered).length;\n      recommendation.textContent = `${tied === 1 ? \"Migliore coppia\" : \"Una delle migliori coppie\"} per profilo attitudinale e sociale, poi copertura: ${analysis.names[top.first]} e ${analysis.names[top.second]}. Copre ${top.covered} su ${top.totalPeers} compagne.`;\n      if (tied > 1) recommendation.textContent += ` ${tied} coppie sono a pari merito.`;\n      if (!ordered.some((pair) => pair.attitudeFloor >= 2 && pair.socialFloor >= 2)) {\n        recommendation.textContent += \" Nessuna coppia ha entrambe le influenze positive almeno medie per tutte e due le candidate: verifica i profili prima della scelta.\";\n      }\n      if (!ordered.some((pair) => pair.covered > 0)) {\n        recommendation.textContent += \" Nessuna coppia copre altre compagne con reciproci sociali o attitudinali: la copertura non distingue le coppie.\";\n      }\n      const table = renderPlayerTable(\n        [\"Coppia\", \"Minimo attitudinale +\", \"Minimo sociale +\", \"Somma livelli +\", \"Compagne coperte\", \"Copertura\", \"Coperte dalla prima\", \"Coperte dalla seconda\", \"In comune\", \"Dettaglio\"],\n        ordered.map((pair) => [\n          `${analysis.names[pair.first]} + ${analysis.names[pair.second]}`,\n          [\"Assente\", \"Bassa\", \"Media\", \"Alta\"][pair.attitudeFloor],\n          [\"Assente\", \"Bassa\", \"Media\", \"Alta\"][pair.socialFloor], pair.profileSum,\n          `${pair.covered} / ${pair.totalPeers}`, pair.totalPeers ? formatPercent(pair.covered / pair.totalPeers) : \"\u2014\",\n          pair.degreeFirst, pair.degreeSecond, pair.shared.length, \"\"\n        ])\n      );\n      table.classList.add(\"captain-ranking\");\n      table.querySelectorAll(\"tbody tr\").forEach((row, index) => {\n        const pair = ordered[index];\n        row.dataset.pair = `${pair.first}-${pair.second}`;\n        const button = document.createElement(\"button\");\n        button.type = \"button\";\n        button.textContent = \"Esamina\";\n        button.setAttribute(\"aria-label\", `Esamina ${analysis.names[pair.first]} e ${analysis.names[pair.second]}`);\n        button.addEventListener(\"click\", () => {\n          captain.value = String(pair.first);\n          deputy.value = String(pair.second);\n          renderDetail();\n        });\n        row.lastElementChild.appendChild(button);\n      });\n      ranking.replaceChildren(table);\n      renderDetail();\n    };\n    captain.addEventListener(\"change\", renderDetail);\n    deputy.addEventListener(\"change\", renderDetail);\n    swap.addEventListener(\"click\", () => {\n      const previous = captain.value;\n      captain.value = deputy.value;\n      deputy.value = previous;\n      renderDetail();\n    });\n    renderRanking();\n    return section;\n  }\n\n  function analyzeCouncil(analysis, members) {\n    const unique = [...new Set(members)].filter((index) => Number.isInteger(index) && index >= 0 && index < analysis.names.length);\n    const selected = new Set(unique);\n    const ranks = { Assente: 0, Bassa: 1, Media: 2, Alta: 3 };\n    const matrix = analysis.matrices.leadershipPos;\n    const peers = analysis.names.flatMap((name, index) => selected.has(index) ? [] : [{\n      index,\n      reachedBy: unique.filter((member) => matrix[member][index] > 0 && matrix[index][member] > 0)\n    }]);\n    const attitudes = unique.map((index) => ranks[analysis.classifications[index].byCategory.Attitudinali.inflPos] || 0);\n    const socials = unique.map((index) => ranks[analysis.classifications[index].byCategory.Sociali.inflPos] || 0);\n    return {\n      members: unique, peers,\n      covered: peers.filter((peer) => peer.reachedBy.length > 0).length,\n      totalPeers: peers.length,\n      attitudeFloor: attitudes.length ? Math.min(...attitudes) : 0,\n      socialFloor: socials.length ? Math.min(...socials) : 0,\n      profileSum: [...attitudes, ...socials].reduce((sum, value) => sum + value, 0)\n    };\n  }\n\n  function* councilCandidates(analysis, size, fixedCaptain = null) {\n    const count = analysis.names.length;\n    if (!Number.isInteger(size) || size < 1 || size > count) return;\n    if (fixedCaptain !== null && (!Number.isInteger(fixedCaptain) || fixedCaptain < 0 || fixedCaptain >= count)) return;\n    const pool = analysis.names.map((_, index) => index).filter((index) => index !== fixedCaptain);\n    const selected = fixedCaptain === null ? [] : [fixedCaptain];\n    function* visit(start) {\n      if (selected.length === size) {\n        yield analyzeCouncil(analysis, selected);\n        return;\n      }\n      const remaining = size - selected.length;\n      for (let index = start; index <= pool.length - remaining; index += 1) {\n        selected.push(pool[index]);\n        yield* visit(index + 1);\n        selected.pop();\n      }\n    }\n    yield* visit(0);\n  }\n\n  function renderCouncilSection(analysis) {\n    const section = document.createElement(\"div\");\n    section.className = \"council-section\";\n    const add = (parent, tag, text, className) => {\n      const element = document.createElement(tag);\n      element.textContent = text;\n      if (className) element.className = className;\n      parent.appendChild(element);\n      return element;\n    };\n    add(section, \"h2\", \"Consiglio della squadra\");\n    add(section, \"p\", \"Imposta il numero totale di consiglieri, capitano incluso: vengono confrontate le composizioni complete e selezionata la migliore. Puoi applicare un\u2019alternativa o modificare i vice manualmente. Il profilo attitudinale e sociale resta il primo criterio; la copertura delle altre compagne il secondo. Tecnica e rapporti interni al consiglio non entrano nella valutazione.\", \"note\");\n    if (!analysis.names.length) {\n      add(section, \"p\", \"Non ci sono giocatrici da selezionare.\", \"note\");\n      return section;\n    }\n    const initial = rankCaptainPairs(analyzeCaptainPairs(analysis))[0];\n    let captainIndex = initial?.first ?? 0;\n    const deputies = new Set(initial ? [initial.second] : []);\n    const control = document.createElement(\"label\");\n    control.className = \"player-control\";\n    control.appendChild(document.createTextNode(\"Capitano del consiglio\"));\n    const captain = document.createElement(\"select\");\n    analysis.names.forEach((name, index) => captain.add(new Option(name, index)));\n    captain.value = String(captainIndex);\n    control.appendChild(captain);\n    section.appendChild(control);\n    const sizeControl = add(section, \"label\", \"Numero totale di consiglieri (capitano incluso)\", \"player-control\");\n    const sizeSelect = document.createElement(\"select\");\n    sizeSelect.className = \"council-size\";\n    analysis.names.forEach((_, index) => sizeSelect.add(new Option(`${index + 1} \u2014 1 capitano e ${index} vice`, index + 1)));\n    sizeSelect.value = String(Math.min(2, analysis.names.length));\n    sizeControl.appendChild(sizeSelect);\n    const lockLabel = add(section, \"label\", \"\", \"council-option\");\n    const lockCaptain = document.createElement(\"input\");\n    lockCaptain.type = \"checkbox\";\n    lockCaptain.checked = true;\n    lockLabel.appendChild(lockCaptain);\n    add(lockLabel, \"span\", \"Mantieni il capitano selezionato nei consigli suggeriti\");\n    add(section, \"p\", \"Ordine: profilo attitudinale e sociale di tutti i membri, poi copertura. A parit\u00e0 di questi criteri i consigli sono equivalenti. Cambiando numero o capitano viene applicata la migliore composizione completa.\", \"note\");\n    const suggestions = add(section, \"div\", \"\", \"council-suggestions\");\n    suggestions.setAttribute(\"aria-live\", \"polite\");\n    const fieldset = document.createElement(\"fieldset\");\n    fieldset.className = \"council-candidates\";\n    add(fieldset, \"legend\", \"Vicecapitani \u2014 modifica la composizione suggerita\");\n    const candidates = document.createElement(\"div\");\n    candidates.className = \"council-options\";\n    fieldset.appendChild(candidates);\n    section.appendChild(fieldset);\n    const detail = document.createElement(\"div\");\n    detail.setAttribute(\"aria-live\", \"polite\");\n    section.appendChild(detail);\n    const render = () => {\n      const members = [captainIndex, ...deputies];\n      const council = analyzeCouncil(analysis, members);\n      candidates.replaceChildren();\n      analysis.names.forEach((name, index) => {\n        const label = document.createElement(\"label\");\n        label.className = \"council-option\";\n        const checkbox = document.createElement(\"input\");\n        checkbox.type = \"checkbox\";\n        checkbox.value = String(index);\n        checkbox.checked = deputies.has(index);\n        checkbox.disabled = index === captainIndex || (!deputies.has(index) && deputies.size >= Number(sizeSelect.value) - 1);\n        label.appendChild(checkbox);\n        const caption = document.createElement(\"span\");\n        add(caption, \"strong\", `${name}${index === captainIndex ? \" \u00b7 Capitano\" : \"\"}`);\n        const profile = analysis.classifications[index].byCategory;\n        add(caption, \"small\", `Attitudinale +: ${profile.Attitudinali.inflPos} \u00b7 Sociale +: ${profile.Sociali.inflPos}`);\n        label.appendChild(caption);\n        candidates.appendChild(label);\n        checkbox.addEventListener(\"change\", () => {\n          if (checkbox.checked) deputies.add(index);\n          else deputies.delete(index);\n          render();\n          candidates.querySelector(`input[value=\"${index}\"]`)?.focus();\n        });\n      });\n      detail.replaceChildren();\n      add(detail, \"h3\", `Consiglio selezionato: ${members.length} / ${sizeSelect.value} membri \u2014 1 capitano e ${deputies.size} vice`);\n      const stats = document.createElement(\"div\");\n      stats.className = \"player-stats\";\n      [\n        [\"Minimo attitudinale +\", [\"Assente\", \"Bassa\", \"Media\", \"Alta\"][council.attitudeFloor]],\n        [\"Minimo sociale +\", [\"Assente\", \"Bassa\", \"Media\", \"Alta\"][council.socialFloor]],\n        [\"Compagne coperte\", `${council.covered} / ${council.totalPeers}`],\n        [\"Copertura\", council.totalPeers ? formatPercent(council.covered / council.totalPeers) : \"Non applicabile\"]\n      ].forEach(([label, value]) => {\n        const card = document.createElement(\"div\");\n        add(card, \"span\", label);\n        add(card, \"strong\", String(value));\n        stats.appendChild(card);\n      });\n      detail.appendChild(stats);\n      add(detail, \"p\", \"Ogni compagna esterna al consiglio conta una sola volta, anche se ha reciproci positivi con pi\u00f9 membri. Aggiungendo un vice cambia anche il numero di compagne esterne su cui si calcola la percentuale.\", \"note\");\n      if (!council.totalPeers) add(detail, \"p\", \"Tutte le giocatrici fanno parte del consiglio: non ci sono compagne esterne su cui calcolare la copertura.\", \"note\");\n      add(detail, \"h3\", \"Membri del consiglio\");\n      detail.appendChild(renderPlayerTable(\n        [\"Giocatrice\", \"Ruolo\", \"Influenza attitudinale +\", \"Influenza sociale +\", \"Compagne esterne coperte\", \"Coperte solo da lei\"],\n        members.map((index) => [analysis.names[index], index === captainIndex ? \"Capitano\" : \"Vicecapitano\", analysis.classifications[index].byCategory.Attitudinali.inflPos, analysis.classifications[index].byCategory.Sociali.inflPos,\n          council.peers.filter((peer) => peer.reachedBy.includes(index)).length,\n          council.peers.filter((peer) => peer.reachedBy.length === 1 && peer.reachedBy[0] === index).length])\n      ));\n      add(detail, \"h3\", \"Copertura della squadra\");\n      const groups = [\n        [\"Raggiunte da un membro\", council.peers.filter((peer) => peer.reachedBy.length === 1), \"captain-only\"],\n        [\"Raggiunte da pi\u00f9 membri\", council.peers.filter((peer) => peer.reachedBy.length > 1), \"captain-shared\"],\n        [\"Non coperte\", council.peers.filter((peer) => !peer.reachedBy.length), \"captain-uncovered\"]\n      ];\n      const chart = document.createElement(\"div\");\n      chart.className = \"captain-coverage\";\n      chart.setAttribute(\"role\", \"img\");\n      chart.setAttribute(\"aria-label\", groups.map(([label, peers]) => `${label}: ${peers.length}`).join(\"; \"));\n      groups.forEach(([label, peers, tone]) => {\n        if (!peers.length) return;\n        const segment = add(chart, \"div\", String(peers.length), tone);\n        segment.style.flexGrow = peers.length;\n        segment.title = `${label}: ${peers.length}`;\n      });\n      if (council.totalPeers) detail.appendChild(chart);\n      const lists = document.createElement(\"div\");\n      lists.className = \"captain-groups\";\n      groups.forEach(([label, peers, tone]) => {\n        const group = add(lists, \"div\", \"\", tone);\n        add(group, \"h4\", `${label} (${peers.length})`);\n        add(group, \"p\", peers.map((peer) => analysis.names[peer.index]).join(\", \") || \"Nessuna\");\n      });\n      detail.appendChild(lists);\n      if (council.totalPeers) detail.appendChild(renderPlayerTable([\"Compagna esterna\", \"Raggiunta da\"], council.peers.map((peer) => [analysis.names[peer.index], peer.reachedBy.map((index) => analysis.names[index]).join(\", \") || \"Nessun membro\"])));\n    };\n    let calculationVersion = 0;\n    const suggest = async () => {\n      const version = ++calculationVersion;\n      fieldset.disabled = true;\n      const size = Number(sizeSelect.value);\n      const fixed = lockCaptain.checked ? captainIndex : null;\n      suggestions.replaceChildren();\n      const status = add(suggestions, \"p\", \"Confronto dei consigli in corso\u2026\", \"note\");\n      let best = [], examined = 0, ties = 0;\n      const equalScore = (a, b) => a.attitudeFloor === b.attitudeFloor && a.socialFloor === b.socialFloor && a.profileSum === b.profileSum && a.covered === b.covered;\n      for (const candidate of councilCandidates(analysis, size, fixed)) {\n        const previous = best[0];\n        best = rankCaptainPairs([...best, candidate]).slice(0, 10);\n        if (!previous || !equalScore(previous, best[0])) ties = 1;\n        else if (equalScore(candidate, best[0])) ties += 1;\n        examined += 1;\n        if (examined % 200 === 0) {\n          status.textContent = `Confronto in corso: ${examined} consigli valutati\u2026`;\n          await new Promise((resolve) => setTimeout(resolve, 0));\n          if (version !== calculationVersion) return;\n        }\n      }\n      if (version !== calculationVersion) return;\n      fieldset.disabled = false;\n      if (!best.length) {\n        status.textContent = \"Nessun consiglio disponibile con questa composizione.\";\n        return;\n      }\n      const apply = (council) => {\n        if (!council.members.includes(captainIndex)) captainIndex = council.members[0];\n        captain.value = String(captainIndex);\n        deputies.clear();\n        council.members.filter((index) => index !== captainIndex).forEach((index) => deputies.add(index));\n        render();\n      };\n      status.textContent = `${examined} consigli completi confrontati, ${ties} a pari merito al primo posto. Mostrati i migliori ${best.length}. ${fixed === null ? \"Capitano modificabile tra i membri: il ruolo non cambia la valutazione.\" : `Capitano mantenuto: ${analysis.names[fixed]}.`}`;\n      add(suggestions, \"h3\", `Consigli suggeriti: ${size} membri (1 capitano e ${size - 1} vice)`);\n      const table = renderPlayerTable(\n        [\"Consiglio\", \"Minimo attitudinale +\", \"Minimo sociale +\", \"Somma livelli +\", \"Compagne coperte\", \"Copertura\", \"Azione\"],\n        best.map((council) => [council.members.map((index) => analysis.names[index]).join(\", \"), [\"Assente\", \"Bassa\", \"Media\", \"Alta\"][council.attitudeFloor], [\"Assente\", \"Bassa\", \"Media\", \"Alta\"][council.socialFloor], council.profileSum, `${council.covered} / ${council.totalPeers}`, council.totalPeers ? formatPercent(council.covered / council.totalPeers) : \"Non applicabile\", \"\"])\n      );\n      table.classList.add(\"council-ranking\");\n      table.querySelectorAll(\"tbody tr\").forEach((row, index) => {\n        const button = add(row.lastElementChild, \"button\", \"Usa questo consiglio\");\n        button.type = \"button\";\n        button.addEventListener(\"click\", () => apply(best[index]));\n      });\n      suggestions.appendChild(table);\n      apply(best[0]);\n    };\n    sizeSelect.addEventListener(\"change\", () => { suggest(); });\n    lockCaptain.addEventListener(\"change\", () => { suggest(); });\n    captain.addEventListener(\"change\", () => {\n      const next = Number(captain.value);\n      if (deputies.delete(next)) deputies.add(captainIndex);\n      captainIndex = next;\n      suggest();\n    });\n    render();\n    suggest();\n    return section;\n  }\n\n  function renderCaptainSection(analysis) {\n    const section = document.createElement(\"div\");\n    const control = document.createElement(\"label\");\n    control.className = \"player-control\";\n    control.appendChild(document.createTextNode(\"Composizione\"));\n    const mode = document.createElement(\"select\");\n    mode.add(new Option(\"Capitano e un vice\", \"pair\"));\n    mode.add(new Option(\"Consiglio: capitano e pi\u00f9 vice\", \"council\"));\n    control.appendChild(mode);\n    const content = document.createElement(\"div\");\n    section.append(control, content);\n    const panels = new Map();\n    const render = () => {\n      if (!panels.has(mode.value)) panels.set(mode.value, mode.value === \"council\" ? renderCouncilSection(analysis) : renderCaptainPairSection(analysis));\n      content.replaceChildren(panels.get(mode.value));\n    };\n    mode.addEventListener(\"change\", render);\n    render();\n    return section;\n  }\n\n  function getPlayerDetails(analysis, index) {\n    const name = analysis.names[index];\n    const key = normalizeName(name);\n    const nameColumn = findNameColumn(analysis.headers);\n    const givenByCategory = Object.fromEntries(CATEGORIES.map((category) => [category, { positive: 0, negative: 0 }]));\n    const knownNames = new Set(analysis.names.map(normalizeName));\n    const questions = analysis.questionMeta.map((meta, questionIndex) => {\n      const received = [];\n      const given = [];\n      analysis.rows.forEach((row) => {\n        const picks = [...new Set(splitNames(row[nameColumn + 1 + questionIndex] || \"\").map(normalizeName))];\n        if (picks.includes(key)) received.push(row[nameColumn]);\n        if (normalizeName(row[nameColumn] || \"\") === key) {\n          given.push(row[nameColumn + 1 + questionIndex] || \"Nessuna scelta\");\n          if (meta.category) {\n            givenByCategory[meta.category][meta.positive ? \"positive\" : \"negative\"] += picks.filter((pick) => pick !== key && knownNames.has(pick)).length;\n          }\n        }\n      });\n      return { ...meta, given: given.join(\"; \") || \"Nessuna risposta\", received };\n    });\n    const relationships = analysis.names.flatMap((other, otherIndex) => {\n      if (otherIndex === index) return [];\n      const m = analysis.matrices;\n      return [{\n        name: other,\n        positiveGiven: m.posMatrix[index][otherIndex],\n        positiveReceived: m.posMatrix[otherIndex][index],\n        negativeGiven: m.negMatrix[index][otherIndex],\n        negativeReceived: m.negMatrix[otherIndex][index],\n        reciprocalPositive: m.reciprociPos[index][otherIndex],\n        reciprocalNegative: m.reciprociNeg[index][otherIndex],\n        bond: m.forzaLegami[index][otherIndex],\n        antagonism: m.forzaAntagonismo[index][otherIndex],\n        unreturnedGiven: m.nonRicambiatePos[index][otherIndex],\n        unreturnedReceived: m.nonRicambiatePos[otherIndex][index]\n      }];\n    });\n    return { name, questions, relationships, givenByCategory };\n  }\n\n  function renderPlayerTable(headers, rows) {\n    const wrap = document.createElement(\"div\");\n    wrap.className = \"table-wrap player-table-wrap\";\n    const table = document.createElement(\"table\");\n    table.className = \"matrix-table\";\n    const head = table.createTHead().insertRow();\n    headers.forEach((label) => {\n      const cell = document.createElement(\"th\");\n      cell.scope = \"col\";\n      cell.textContent = label;\n      head.appendChild(cell);\n    });\n    const body = table.createTBody();\n    rows.forEach((values) => {\n      const row = body.insertRow();\n      values.forEach((value, index) => {\n        const cell = document.createElement(index ? \"td\" : \"th\");\n        if (!index) cell.scope = \"row\";\n        cell.textContent = value;\n        row.appendChild(cell);\n      });\n    });\n    wrap.appendChild(table);\n    return wrap;\n  }\n\n  function renderPlayerBars(title, rows, series) {\n    const chart = document.createElement(\"section\");\n    chart.className = \"player-chart\";\n    const heading = document.createElement(\"h3\");\n    heading.textContent = title;\n    chart.appendChild(heading);\n    const maximum = Math.max(1, ...rows.flatMap((row) => row.values));\n    rows.forEach((row) => {\n      const group = document.createElement(\"div\");\n      group.className = \"player-bar-group\";\n      const label = document.createElement(\"strong\");\n      label.textContent = row.name;\n      group.appendChild(label);\n      row.values.forEach((value, index) => {\n        const line = document.createElement(\"div\");\n        line.className = \"player-bar-line\";\n        const caption = document.createElement(\"span\");\n        caption.textContent = series[index].label;\n        const track = document.createElement(\"div\");\n        track.className = \"player-bar-track\";\n        const bar = document.createElement(\"div\");\n        bar.className = `player-bar ${series[index].tone}`;\n        bar.style.width = `${value / maximum * 100}%`;\n        track.appendChild(bar);\n        track.setAttribute(\"aria-hidden\", \"true\");\n        const number = document.createElement(\"strong\");\n        number.textContent = formatNumber(value);\n        line.append(caption, track, number);\n        group.appendChild(line);\n      });\n      chart.appendChild(group);\n    });\n    return chart;\n  }\n\n  function renderPlayerNetwork(name, relationships, metric, label) {\n    const wrapper = document.createElement(\"div\");\n    wrapper.className = \"player-network\";\n    const connections = relationships.filter((row) => row[metric] > 0);\n    if (!connections.length) {\n      const empty = document.createElement(\"p\");\n      empty.className = \"note\";\n      empty.textContent = \"Nessun legame per questo indicatore.\";\n      wrapper.appendChild(empty);\n      return wrapper;\n    }\n    const ns = \"http://www.w3.org/2000/svg\";\n    const svgElement = (tag, attrs, text) => {\n      const el = document.createElementNS(ns, tag);\n      Object.entries(attrs).forEach(([key, value]) => el.setAttribute(key, value));\n      if (text != null) el.textContent = text;\n      return el;\n    };\n    const height = Math.max(320, connections.length * 52 + 40);\n    const svg = svgElement(\"svg\", { viewBox: `0 0 800 ${height}`, role: \"img\", \"aria-label\": `${label}: relazioni di ${name}` });\n    svg.appendChild(svgElement(\"title\", {}, `${label} \u2014 ${name}`));\n    const maximum = Math.max(...connections.map((row) => row[metric]));\n    connections.forEach((row, index) => {\n      const y = 40 + index * (height - 80) / Math.max(1, connections.length - 1);\n      const line = svgElement(\"line\", { x1: 220, y1: height / 2, x2: 500, y2: y, stroke: \"#688d83\", \"stroke-width\": 1 + row[metric] / maximum * 5 });\n      line.setAttribute(\"data-player-link\", row.name);\n      line.setAttribute(\"data-value\", row[metric]);\n      line.setAttribute(\"data-y\", y + 5);\n      line.appendChild(svgElement(\"title\", {}, `${row.name}: ${row[metric]}`));\n      svg.appendChild(line);\n      svg.appendChild(svgElement(\"circle\", { cx: 500, cy: y, r: 7, fill: \"#688d83\" }));\n      svg.appendChild(svgElement(\"text\", { x: 518, y: y + 5, \"font-size\": 14, fill: \"#1c201a\" }, `${row.name} (${row[metric]})`));\n    });\n    svg.appendChild(svgElement(\"circle\", { cx: 220, cy: height / 2, r: 12, fill: \"#b65a2a\" }));\n    svg.appendChild(svgElement(\"text\", { x: 200, y: height / 2 + 5, \"text-anchor\": \"end\", \"font-size\": 14, \"font-weight\": \"bold\", fill: \"#1c201a\" }, name));\n    wrapper.appendChild(svg);\n    return wrapper;\n  }\n\n  function playerComparisonDelta(target, delta, lowerIsBetter, ordinal = false) {\n    if (!Number.isFinite(delta) || delta === 0) return;\n    const indicator = document.createElement(\"span\");\n    const better = lowerIsBetter ? delta < 0 : delta > 0;\n    indicator.className = `player-delta ${better ? \"player-delta-good\" : \"player-delta-bad\"}`;\n    const direction = delta > 0 ? \"\u25b2\" : \"\u25bc\";\n    indicator.textContent = ordinal ? direction : `${direction} ${delta > 0 ? \"+\" : \"\"}${formatNumber(delta)}`;\n    indicator.setAttribute(\"aria-label\", ordinal ? (better ? \"Miglioramento della classificazione\" : \"Peggioramento della classificazione\") : `${better ? \"Miglioramento\" : \"Peggioramento\"}: ${delta > 0 ? \"+\" : \"\"}${formatNumber(delta)}`);\n    target.appendChild(indicator);\n  }\n\n  function comparePlayerPanels(panelA, panelB) {\n    const cardsA = Array.from(panelA.querySelectorAll(\".player-stats > div\"));\n    const cardsB = Array.from(panelB.querySelectorAll(\".player-stats > div\"));\n    cardsB.forEach((card, index) => {\n      const previous = cardsA[index]?.querySelector(\"strong\");\n      const current = card.querySelector(\"strong\");\n      if (!previous || !current) return;\n      const label = card.querySelector(\"span\").textContent;\n      const lower = /negative|negativi|antagonismo|non ricambiate/i.test(label);\n      playerComparisonDelta(card, Number(current.textContent.replace(\",\", \".\")) - Number(previous.textContent.replace(\",\", \".\")), lower);\n    });\n    const tablesA = Array.from(panelA.querySelectorAll(\".player-table-wrap table\"));\n    const tablesB = Array.from(panelB.querySelectorAll(\".player-table-wrap table\"));\n    tablesB.forEach((table, index) => { if (tablesA[index]) compareTables(tablesA[index], table); });\n    comparePlayerCharts(panelA, panelB);\n    syncDualScroll(panelA, panelB);\n  }\n\n  function comparePlayerCharts(panelA, panelB) {\n    const chartsA = Array.from(panelA.querySelectorAll(\".player-chart\"));\n    panelB.querySelectorAll(\".player-chart\").forEach(chartB => {\n      const title = chartB.querySelector(\"h3\")?.textContent;\n      const chartA = chartsA.find(chart => chart.querySelector(\"h3\")?.textContent === title);\n      if (!chartA) return;\n      const groupsA = new Map(Array.from(chartA.querySelectorAll(\".player-bar-group\"), group => [group.querySelector(\"strong\")?.textContent, group]));\n      chartB.querySelectorAll(\".player-bar-group\").forEach(groupB => {\n        const groupA = groupsA.get(groupB.querySelector(\"strong\")?.textContent);\n        if (!groupA) return;\n        const linesA = Array.from(groupA.querySelectorAll(\".player-bar-line\"));\n        groupB.querySelectorAll(\".player-bar-line\").forEach((line, index) => {\n          const before = linesA[index]?.querySelector(\"strong\");\n          const after = line.querySelector(\"strong\");\n          if (!before || !after) return;\n          const caption = line.querySelector(\"span\")?.textContent || \"\";\n          playerComparisonDelta(after, Number(after.textContent.replace(\",\", \".\")) - Number(before.textContent.replace(\",\", \".\")), lowerComparisonIsBetter(`${title} ${caption}`));\n        });\n      });\n    });\n    const selectA = panelA.querySelector(\".player-section select\"), selectB = panelB.querySelector(\".player-section select\");\n    if (!selectA || !selectB || selectA.value !== selectB.value) return;\n    const graphB = panelB.querySelector(\".player-network svg\");\n    const metricLabel = selectB.options[selectB.selectedIndex]?.textContent || \"\";\n    const metricChartA = chartsA.find(chart => chart.querySelector(\"h3\")?.textContent === metricLabel);\n    const metricChartB = Array.from(panelB.querySelectorAll(\".player-chart\")).find(chart => chart.querySelector(\"h3\")?.textContent === metricLabel);\n    if (!metricChartA || !metricChartB) return;\n    const chartValues = chart => new Map(Array.from(chart.querySelectorAll(\".player-bar-group\"), group => [group.querySelector(\"strong\")?.textContent, Number(group.querySelector(\".player-bar-line strong\")?.firstChild?.textContent.replace(\",\", \".\"))]));\n    const old = chartValues(metricChartA), current = chartValues(metricChartB);\n    const disappeared = [...current].filter(([name, value]) => value === 0 && old.get(name) > 0);\n    if (disappeared.length) {\n      const note = document.createElement(\"p\"); note.className = \"note comparison-network-note\";\n      note.textContent = `Legami passati a zero: ${disappeared.map(([name]) => `${name} (${formatNumber(old.get(name))} \u2192 0)`).join(\", \")}.`;\n      panelB.querySelector(\".player-network\").appendChild(note);\n    }\n    if (!graphB) return;\n    graphB.querySelectorAll(\"[data-player-link]\").forEach(el => {\n      const name = el.getAttribute(\"data-player-link\");\n      if (!old.has(name)) return;\n      const delta = Number(el.getAttribute(\"data-value\")) - old.get(name);\n      if (!delta) return;\n      const text = document.createElementNS(\"http://www.w3.org/2000/svg\", \"text\");\n      text.setAttribute(\"x\", \"690\"); text.setAttribute(\"y\", el.getAttribute(\"data-y\"));\n      text.setAttribute(\"font-size\", \"14\"); text.setAttribute(\"font-weight\", \"bold\");\n      const better = lowerComparisonIsBetter(selectB.options[selectB.selectedIndex]?.textContent || \"\") ? delta < 0 : delta > 0;\n      text.setAttribute(\"fill\", better ? \"#176d3c\" : \"#ad2822\");\n      text.setAttribute(\"class\", \"comparison-network-note\");\n      text.textContent = `${delta > 0 ? \"\u25b2 +\" : \"\u25bc \"}${formatNumber(delta)}`;\n      graphB.appendChild(text);\n    });\n  }\n\n  function compareVisualSummaries(panelA, panelB) {\n    const categoryA = panelA.querySelector('.team-category-filters [aria-pressed=\"true\"]')?.textContent;\n    const categoryB = panelB.querySelector('.team-category-filters [aria-pressed=\"true\"]')?.textContent;\n    if (categoryA !== categoryB) return;\n    const cardsA = new Map(Array.from(panelA.querySelectorAll(\".summary-card\"), card => [card.querySelector(\".label\")?.textContent, card]));\n    panelB.querySelectorAll(\".summary-card\").forEach(card => {\n      const label = card.querySelector(\".label\")?.textContent;\n      const before = cardsA.get(label)?.querySelector(\"strong\"), after = card.querySelector(\"strong\");\n      if (!before || !after) return;\n      const parse = el => { const match = el.textContent.match(/^(\\d+)(?: passaggi)?$/); return match ? Number(match[1]) : null; };\n      const a = parse(before), b = parse(after);\n      if (a !== null && b !== null && label === \"Senza scelte ricambiate\") playerComparisonDelta(card, b - a, true);\n    });\n    const methodA = panelA.querySelectorAll(\".summary-method p:first-of-type strong\");\n    const methodB = panelB.querySelectorAll(\".summary-method p:first-of-type strong\");\n    methodB.forEach((value, index) => {\n      const a = comparisonValue(methodA[index]), b = comparisonValue(value);\n      if (a !== null && b !== null) playerComparisonDelta(value, b - a, false);\n    });\n    const listsA = new Map(Array.from(panelA.querySelectorAll(\".top-questions-card\"), card => [card.querySelector(\"h3\")?.textContent.trim(), card]));\n    panelB.querySelectorAll(\".top-questions-card\").forEach(cardB => {\n      const cardA = listsA.get(cardB.querySelector(\"h3\")?.textContent.trim());\n      if (!cardA) return;\n      const itemKey = item => `${item.closest(\".top-questions-column\")?.querySelector(\"h4\")?.textContent || \"\"}::${item.querySelector(\"span\")?.textContent}`;\n      const old = new Map(Array.from(cardA.querySelectorAll(\".top-questions-item\"), item => [itemKey(item), item]));\n      cardB.querySelectorAll(\".top-questions-item\").forEach(item => {\n        const previous = old.get(itemKey(item));\n        if (!previous) return;\n        const before = previous.querySelector(\".top-questions-count\"), after = item.querySelector(\".top-questions-count\");\n        const lower = Boolean(item.closest(\".top-questions-negative\")) || Boolean(cardB.closest(\".top-questions-negative\"));\n        playerComparisonDelta(after, Number(after.textContent) - Number(before.textContent), lower);\n      });\n    });\n    const canvasesA = Array.from(panelA.querySelectorAll(\"canvas\"));\n    panelB.querySelectorAll(\"canvas\").forEach((canvas, index) => {\n      const a = canvasesA[index]?._networkState, b = canvas._networkState;\n      if (!a || !b) return;\n      const key = (state, edge) => JSON.stringify(edge.map(i => state.nodes[i].name).sort());\n      const old = new Map(a.edges.map((edge, i) => [key(a, edge), a.strengths[i]]));\n      const current = new Map(b.edges.map((edge, i) => [key(b, edge), b.strengths[i]]));\n      const common = new Set(a.nodes.map(node => node.name).filter(name => b.nodes.some(node => node.name === name)));\n      b.edgeDeltas = b.edges.map((edge, i) => edge.every(n => common.has(b.nodes[n].name)) ? b.strengths[i] - (old.get(key(b, edge)) || 0) : 0);\n      const removed = a.edges.filter(edge => edge.every(n => common.has(a.nodes[n].name)) && !current.has(key(a, edge)));\n      const changes = b.edgeDeltas.filter(Boolean).length + removed.length;\n      const note = document.createElement(\"p\"); note.className = \"note comparison-network-note\";\n      note.textContent = `Grafo B rispetto ad A: ${changes} legami cambiati. Blu: forza aumentata o legame nuovo; arancione: forza diminuita. ${removed.length ? `Legami scomparsi: ${removed.map(edge => edge.map(i => a.nodes[i].name).join(\" \u2013 \")).join(\", \")}.` : \"\"} Il colore indica la variazione, non un giudizio di valore.`;\n      canvas.parentElement.appendChild(note);\n      drawNetwork(canvas.getContext(\"2d\"), b);\n    });\n  }\n\n  function renderPlayerComparison({ datasetA, datasetB }) {\n    const section = document.createElement(\"div\");\n    const heading = document.createElement(\"h2\");\n    heading.textContent = \"Confronto schede giocatrice\";\n    section.appendChild(heading);\n    const modeLabel = document.createElement(\"label\");\n    modeLabel.className = \"player-control\";\n    modeLabel.appendChild(document.createTextNode(\"Tipo di confronto\"));\n    const mode = document.createElement(\"select\");\n    mode.add(new Option(\"Stessa giocatrice nei dataset A e B\", \"datasets\"));\n    mode.add(new Option(\"Due giocatrici nello stesso dataset\", \"players\"));\n    mode.value = playerCompareMode;\n    modeLabel.appendChild(mode);\n    section.appendChild(modeLabel);\n    const controls = document.createElement(\"div\");\n    const panels = document.createElement(\"div\");\n    panels.className = \"dual-view\";\n    const legend = document.createElement(\"p\");\n    legend.className = \"note\";\n    legend.textContent = \"Le variazioni nella scheda a destra sono calcolate rispetto a quella a sinistra. Verde: miglioramento; rosso: peggioramento. Le frecce indicano aumento o diminuzione.\";\n    section.append(controls, legend, panels);\n\n    const addSelect = (labelText, values, selected, onChange) => {\n      const label = document.createElement(\"label\");\n      label.className = \"player-control\";\n      label.appendChild(document.createTextNode(labelText));\n      const select = document.createElement(\"select\");\n      values.forEach(([value, text]) => select.add(new Option(text, value)));\n      select.value = selected;\n      select.addEventListener(\"change\", () => onChange(select.value));\n      label.appendChild(select);\n      controls.appendChild(label);\n    };\n    const addPanel = (dataset, name) => {\n      const panel = document.createElement(\"div\");\n      panel.className = \"view-panel\";\n      const label = document.createElement(\"p\");\n      label.className = \"note\";\n      label.textContent = dataset.name;\n      panel.appendChild(label);\n      if (dataset.analysis.names.includes(name)) {\n        panel.appendChild(renderPlayerSection(dataset.analysis, name));\n      } else {\n        const note = document.createElement(\"p\");\n        note.className = \"note\";\n        note.textContent = `${name} non \u00e8 presente in questo dataset.`;\n        panel.appendChild(note);\n      }\n      panels.appendChild(panel);\n    };\n    const render = () => {\n      controls.replaceChildren();\n      panels.replaceChildren();\n      if (playerCompareMode === \"datasets\") {\n        const names = [...new Set([...datasetA.analysis.names, ...datasetB.analysis.names])];\n        if (!names.includes(playerCompareName)) playerCompareName = names[0];\n        if (!names.length) return;\n        addSelect(\"Giocatrice\", names.map((name) => [name, name]), playerCompareName, (value) => {\n          playerCompareName = value;\n          render();\n        });\n        addPanel(datasetA, playerCompareName);\n        addPanel(datasetB, playerCompareName);\n        if (datasetA.analysis.names.includes(playerCompareName) && datasetB.analysis.names.includes(playerCompareName)) {\n          comparePlayerPanels(panels.children[0], panels.children[1]);\n        }\n      } else {\n        const available = getVisibleDatasets();\n        if (!available.some((dataset) => dataset.id === playerCompareDatasetId)) playerCompareDatasetId = datasetA.id;\n        const dataset = available.find((entry) => entry.id === playerCompareDatasetId);\n        addSelect(\"Dataset\", available.map((entry) => [entry.id, entry.name]), dataset.id, (value) => {\n          playerCompareDatasetId = value;\n          render();\n        });\n        const names = dataset.analysis.names;\n        if (!names.length) return;\n        [0, 1].forEach((index) => {\n          if (!names.includes(playerCompareNames[index])) playerCompareNames[index] = names[index] || names[0];\n          addSelect(`Giocatrice ${index + 1}`, names.map((name) => [name, name]), playerCompareNames[index], (value) => {\n            playerCompareNames[index] = value;\n            render();\n          });\n          addPanel(dataset, playerCompareNames[index]);\n        });\n        comparePlayerPanels(panels.children[0], panels.children[1]);\n      }\n    };\n    let syncingMetric = false;\n    panels.addEventListener(\"change\", event => {\n      if (syncingMetric || panels.children.length !== 2 || !panels.children[0].querySelector(\".player-section\") || !panels.children[1].querySelector(\".player-section\")) return;\n      const sourcePanel = event.target.closest(\".view-panel\");\n      if (sourcePanel && event.target.matches(\".player-section select\")) {\n        const otherPanel = sourcePanel === panels.children[0] ? panels.children[1] : panels.children[0];\n        const other = otherPanel.querySelector(\".player-section select\");\n        if (other && other.value !== event.target.value) {\n          syncingMetric = true;\n          other.value = event.target.value;\n          other.dispatchEvent(new Event(\"change\", { bubbles: true }));\n          syncingMetric = false;\n        }\n      }\n      panels.children[1].querySelectorAll(\".player-delta, .comparison-network-note\").forEach(el => el.remove());\n      comparePlayerPanels(panels.children[0], panels.children[1]);\n    });\n    mode.addEventListener(\"change\", () => {\n      playerCompareMode = mode.value;\n      render();\n    });\n    render();\n    return section;\n  }\n\n  function renderPlayerSection(analysis, fixedName = null) {\n    const section = document.createElement(\"div\");\n    section.className = \"player-section\";\n    const heading = document.createElement(\"h2\");\n    heading.textContent = \"Scheda giocatrice\";\n    section.appendChild(heading);\n    if (!analysis.names.length) return section;\n    const control = document.createElement(\"label\");\n    control.className = \"player-control\";\n    control.appendChild(document.createTextNode(\"Giocatrice\"));\n    const select = document.createElement(\"select\");\n    analysis.names.forEach((name, index) => select.add(new Option(name, index)));\n    select.value = String(fixedName === null ? (playerSelections.get(analysis) || 0) : analysis.names.indexOf(fixedName));\n    control.appendChild(select);\n    if (fixedName === null) section.appendChild(control);\n    const content = document.createElement(\"div\");\n    section.appendChild(content);\n    const metrics = [\n      [\"positiveReceived\", \"Scelte positive ricevute\"], [\"positiveGiven\", \"Scelte positive date\"],\n      [\"negativeReceived\", \"Scelte negative ricevute\"], [\"negativeGiven\", \"Scelte negative date\"],\n      [\"reciprocalPositive\", \"Reciproci positivi\"], [\"reciprocalNegative\", \"Reciproci negativi\"],\n      [\"bond\", \"Forza legami\"], [\"antagonism\", \"Forza antagonismo\"],\n      [\"unreturnedGiven\", \"Positive date e non ricambiate\"], [\"unreturnedReceived\", \"Positive ricevute e non ricambiate\"]\n    ];\n    let selectedMetric = metrics[0][0];\n    const render = () => {\n      const index = Number(select.value);\n      if (fixedName === null) playerSelections.set(analysis, index);\n      const details = getPlayerDetails(analysis, index);\n      const summary = analysis.summaryRows[index];\n      const classification = analysis.classifications[index];\n      content.replaceChildren();\n      const title = document.createElement(\"h3\");\n      title.textContent = details.name;\n      content.appendChild(title);\n      const labels = document.createElement(\"p\");\n      labels.className = \"player-labels\";\n      labels.textContent = classification.label;\n      content.appendChild(labels);\n      const cards = document.createElement(\"div\");\n      cards.className = \"player-stats\";\n      metrics.forEach(([key, label]) => {\n        const card = document.createElement(\"div\");\n        const caption = document.createElement(\"span\");\n        caption.textContent = label;\n        const value = document.createElement(\"strong\");\n        value.textContent = formatNumber(details.relationships.reduce((sum, row) => sum + row[key], 0));\n        card.append(caption, value);\n        cards.appendChild(card);\n      });\n      content.appendChild(cards);\n      const balance = document.createElement(\"p\");\n      balance.textContent = `Equilibrio relazionale: ${classification.equilibrio}`;\n      content.appendChild(balance);\n      content.appendChild(renderPlayerTable(\n        [\"Ambito\", \"Scelte ricevute +\", \"Scelte ricevute \u2212\", \"Influenza positiva\", \"Influenza negativa\", \"Etichetta\"],\n        [\n          [\"Totale\", summary.positiveReceived.Totali, summary.negativeReceived.Totali, classification.inflPos, classification.inflNeg, classification.label],\n          ...CATEGORIES.map((category) => [category, summary.positiveReceived[category], summary.negativeReceived[category], classification.byCategory[category].inflPos, classification.byCategory[category].inflNeg, classification.byCategory[category].label])\n        ]\n      ));\n      const note = document.createElement(\"p\");\n      note.className = \"note\";\n      note.textContent = \"Le influenze mantengono il confronto con la media dell\u2019intera squadra. I grafici e le relazioni includono solo la giocatrice selezionata. Le etichette descrivono le percezioni espresse nelle risposte.\";\n      content.appendChild(note);\n      content.appendChild(renderPlayerBars(\"Scelte ricevute per categoria\", CATEGORIES.map((category) => ({\n        name: category, values: [summary.positiveReceived[category], summary.negativeReceived[category]]\n      })), [{ label: \"Positive\", tone: \"positive\" }, { label: \"Negative\", tone: \"negative\" }]));\n      content.appendChild(renderPlayerBars(\"Scelte date per categoria\", CATEGORIES.map((category) => ({\n        name: category, values: [details.givenByCategory[category].positive, details.givenByCategory[category].negative]\n      })), [{ label: \"Positive\", tone: \"positive\" }, { label: \"Negative\", tone: \"negative\" }]));\n      const relationHeading = document.createElement(\"h3\");\n      relationHeading.textContent = \"Relazioni con le compagne\";\n      content.appendChild(relationHeading);\n      const metricControl = document.createElement(\"label\");\n      metricControl.className = \"player-control\";\n      metricControl.appendChild(document.createTextNode(\"Indicatore del grafico e della rete\"));\n      const metricSelect = document.createElement(\"select\");\n      metrics.forEach(([key, label]) => metricSelect.add(new Option(label, key)));\n      metricSelect.value = selectedMetric;\n      metricControl.appendChild(metricSelect);\n      content.appendChild(metricControl);\n      const graphs = document.createElement(\"div\");\n      content.appendChild(graphs);\n      const renderGraphs = () => {\n        selectedMetric = metricSelect.value;\n        const label = metrics.find(([key]) => key === selectedMetric)[1];\n        const ordered = [...details.relationships].sort((a, b) => b[selectedMetric] - a[selectedMetric]);\n        graphs.replaceChildren(renderPlayerBars(label, ordered.map((row) => ({ name: row.name, values: [row[selectedMetric]] })), [{ label: \"Valore\", tone: /negative|Negative|antagonism/.test(selectedMetric) ? \"negative\" : \"positive\" }]));\n        const graphNote = document.createElement(\"p\");\n        graphNote.className = \"note\";\n        graphNote.textContent = `${label}: ogni collegamento riguarda ${details.name}; tra parentesi il valore. La rete esclude i legami tra le altre compagne e quelli con valore zero.`;\n        graphs.append(graphNote, renderPlayerNetwork(details.name, ordered, selectedMetric, label));\n      };\n      metricSelect.addEventListener(\"change\", renderGraphs);\n      renderGraphs();\n      content.appendChild(renderPlayerTable([\"Compagna\", ...metrics.map(([, label]) => label)], details.relationships.map((row) => [row.name, ...metrics.map(([key]) => row[key])])));\n      const questionHeading = document.createElement(\"h3\");\n      questionHeading.textContent = \"Dettaglio per domanda\";\n      content.appendChild(questionHeading);\n      const questionNote = document.createElement(\"p\");\n      questionNote.className = \"note\";\n      questionNote.textContent = \"Tutte le risposte date e i nomi di chi ha scelto la giocatrice. Le domande senza categoria sono visibili qui ma, come nelle analisi generali, sono escluse dai conteggi.\";\n      content.appendChild(questionNote);\n      content.appendChild(renderPlayerTable([\"Domanda\", \"Categoria\", \"Segno\", \"Scelte date\", \"Scelte ricevute da\", \"Numero ricevute\"], details.questions.map((question) => [question.question, question.category || \"Non classificata\", question.positive ? \"+\" : \"\u2212\", question.given, question.received.join(\", \") || \"Nessuna scelta\", question.received.length])));\n    };\n    select.addEventListener(\"change\", render);\n    render();\n    return section;\n  }\n\n  function renderResponsesSection(analysis) {\n    const section = document.createElement(\"div\");\n    const heading = document.createElement(\"h2\");\n    heading.textContent = \"Risposte del modulo\";\n    section.appendChild(heading);\n\n    const note = document.createElement(\"p\");\n    note.className = \"note\";\n    note.textContent = \"Naviga per atleta e consulta tutte le risposte organizzate per categoria.\";\n    section.appendChild(note);\n\n    const list = document.createElement(\"div\");\n    list.className = \"responses-list\";\n    section.appendChild(list);\n\n    const responseData = buildResponsesData(analysis);\n\n    list.innerHTML = \"\";\n    responseData.forEach((item) => {\n      const details = document.createElement(\"details\");\n      details.className = \"response-card\";\n\n      const summary = document.createElement(\"summary\");\n      const title = document.createElement(\"span\");\n      title.textContent = item.name;\n      const meta = document.createElement(\"span\");\n      meta.className = \"response-meta\";\n      meta.textContent = `${item.counts.positive} positive \u00b7 ${item.counts.negative} negative`;\n      summary.appendChild(title);\n      summary.appendChild(meta);\n      details.appendChild(summary);\n\n      const grid = document.createElement(\"div\");\n      grid.className = \"response-grid\";\n\n      item.groups.forEach((group) => {\n        const groupEl = document.createElement(\"div\");\n        groupEl.className = \"response-group\";\n        const h4 = document.createElement(\"h4\");\n        h4.textContent = group.title;\n        const pill = document.createElement(\"span\");\n        pill.className = \"response-pill\";\n        pill.textContent = group.count;\n        h4.appendChild(pill);\n        groupEl.appendChild(h4);\n\n        const items = document.createElement(\"div\");\n        items.className = \"response-items\";\n        group.items.forEach((entry) => {\n          const row = document.createElement(\"div\");\n          row.className = `response-item ${entry.sentiment || \"\"}`.trim();\n\n          const question = document.createElement(\"div\");\n          question.className = \"response-question\";\n          question.textContent = entry.question;\n\n          const answer = document.createElement(\"div\");\n          answer.className = \"response-answer\";\n          if (entry.answer) {\n            answer.textContent = entry.answer;\n          } else {\n            answer.textContent = \"Nessuna risposta\";\n            answer.classList.add(\"empty\");\n          }\n\n          row.appendChild(question);\n          row.appendChild(answer);\n          items.appendChild(row);\n        });\n        groupEl.appendChild(items);\n        grid.appendChild(groupEl);\n      });\n\n      details.appendChild(grid);\n      list.appendChild(details);\n    });\n\n    return section;\n  }\n\n  function renderTopQuestionsSection(analysis) {\n    const section = document.createElement(\"div\");\n    const heading = document.createElement(\"h2\");\n    heading.textContent = \"Domande con pi\\u00f9 risposte ricevute\";\n    section.appendChild(heading);\n\n    const note = document.createElement(\"p\");\n    note.className = \"note\";\n    note.textContent = \"Per ogni atleta mostra le domande con pi\\u00f9 risposte positive e negative ricevute.\";\n    section.appendChild(note);\n\n    const controls = document.createElement(\"div\");\n    controls.className = \"top-questions-controls\";\n    const label = document.createElement(\"label\");\n    label.textContent = \"Numero di domande per atleta\";\n    const input = document.createElement(\"input\");\n    input.type = \"number\";\n    input.min = \"1\";\n    const maxLimit = Math.max(analysis.questionStats.posLabels.length, analysis.questionStats.negLabels.length, 1);\n    input.max = String(maxLimit);\n    input.value = \"3\";\n    label.appendChild(input);\n    controls.appendChild(label);\n    section.appendChild(controls);\n\n    const list = document.createElement(\"div\");\n    list.className = \"top-questions-list\";\n    section.appendChild(list);\n\n    const renderList = (limit) => {\n      list.innerHTML = \"\";\n      analysis.names.forEach((name, index) => {\n        const card = document.createElement(\"div\");\n        card.className = \"response-card top-questions-card\";\n\n        const title = document.createElement(\"h3\");\n        title.textContent = name;\n        card.appendChild(title);\n\n        const grid = document.createElement(\"div\");\n        grid.className = \"top-questions-grid\";\n\n        grid.appendChild(renderTopQuestionColumn(\n          \"Positive ricevute\",\n          analysis.questionStats.posLabels,\n          analysis.questionStats.posReceivedByQuestion[index],\n          limit,\n          \"positive\"\n        ));\n        grid.appendChild(renderTopQuestionColumn(\n          \"Negative ricevute\",\n          analysis.questionStats.negLabels,\n          analysis.questionStats.negReceivedByQuestion[index],\n          limit,\n          \"negative\"\n        ));\n\n        card.appendChild(grid);\n        list.appendChild(card);\n      });\n    };\n\n    const normalizeLimit = () => {\n      const parsed = Number.parseInt(input.value, 10);\n      const safe = Number.isFinite(parsed) ? parsed : 1;\n      return Math.max(1, Math.min(maxLimit, safe));\n    };\n\n    input.addEventListener(\"input\", () => {\n      const limit = normalizeLimit();\n      input.value = String(limit);\n      renderList(limit);\n    });\n\n    renderList(normalizeLimit());\n    return section;\n  }\n\n  function renderTopRecipientsSection(analysis) {\n    const section = document.createElement(\"div\");\n    const heading = document.createElement(\"h2\");\n    heading.textContent = \"Atlete pi\\u00f9 scelte per domanda\";\n    section.appendChild(heading);\n\n    const note = document.createElement(\"p\");\n    note.className = \"note\";\n    note.textContent = \"Per ogni domanda mostra le atlete che hanno ricevuto pi\\u00f9 risposte.\";\n    section.appendChild(note);\n\n    const controls = document.createElement(\"div\");\n    controls.className = \"top-questions-controls\";\n    const label = document.createElement(\"label\");\n    label.textContent = \"Numero di atlete per domanda\";\n    const input = document.createElement(\"input\");\n    input.type = \"number\";\n    input.min = \"1\";\n    input.max = String(Math.max(analysis.names.length, 1));\n    input.value = \"3\";\n    label.appendChild(input);\n    controls.appendChild(label);\n    section.appendChild(controls);\n\n    const list = document.createElement(\"div\");\n    list.className = \"top-questions-list\";\n    section.appendChild(list);\n\n    const renderList = (limit) => {\n      list.innerHTML = \"\";\n      const grid = document.createElement(\"div\");\n      grid.className = \"top-questions-grid\";\n      const posGroup = document.createElement(\"div\");\n      const posHeading = document.createElement(\"h3\");\n      posHeading.textContent = \"Domande positive\";\n      posGroup.appendChild(posHeading);\n      const posList = document.createElement(\"div\");\n      posList.className = \"top-questions-list\";\n      analysis.questionStats.posLabels.forEach((question, index) => {\n        posList.appendChild(renderTopRecipientsQuestionCard(\n          question,\n          analysis.names,\n          analysis.questionStats.posReceivedByQuestion,\n          index,\n          limit,\n          \"positive\"\n        ));\n      });\n      posGroup.appendChild(posList);\n      grid.appendChild(posGroup);\n\n      const negGroup = document.createElement(\"div\");\n      const negHeading = document.createElement(\"h3\");\n      negHeading.textContent = \"Domande negative\";\n      negGroup.appendChild(negHeading);\n      const negList = document.createElement(\"div\");\n      negList.className = \"top-questions-list\";\n      analysis.questionStats.negLabels.forEach((question, index) => {\n        negList.appendChild(renderTopRecipientsQuestionCard(\n          question,\n          analysis.names,\n          analysis.questionStats.negReceivedByQuestion,\n          index,\n          limit,\n          \"negative\"\n        ));\n      });\n      negGroup.appendChild(negList);\n      grid.appendChild(negGroup);\n      list.appendChild(grid);\n    };\n\n    const normalizeLimit = () => {\n      const parsed = Number.parseInt(input.value, 10);\n      const safe = Number.isFinite(parsed) ? parsed : 1;\n      const max = Math.max(analysis.names.length, 1);\n      return Math.max(1, Math.min(max, safe));\n    };\n\n    input.addEventListener(\"input\", () => {\n      const limit = normalizeLimit();\n      input.value = String(limit);\n      renderList(limit);\n    });\n\n    renderList(normalizeLimit());\n    return section;\n  }\n\n  function renderTopRecipientsQuestionCard(question, names, matrixByAthlete, questionIndex, limit, tone) {\n    const card = document.createElement(\"div\");\n    card.className = \"response-card top-questions-card\";\n    if (tone === \"positive\") {\n      card.classList.add(\"top-questions-positive\");\n    } else if (tone === \"negative\") {\n      card.classList.add(\"top-questions-negative\");\n    }\n\n    const title = document.createElement(\"h3\");\n    title.textContent = question;\n    card.appendChild(title);\n\n    const items = buildTopRecipientsList(names, matrixByAthlete, questionIndex, limit);\n    if (!items.length) {\n      const empty = document.createElement(\"p\");\n      empty.className = \"note\";\n      empty.textContent = \"Nessuna risposta.\";\n      card.appendChild(empty);\n      return card;\n    }\n\n    const list = document.createElement(\"ol\");\n    list.className = \"top-questions-items\";\n    items.forEach((item) => {\n      const li = document.createElement(\"li\");\n      li.className = \"top-questions-item\";\n      const label = document.createElement(\"span\");\n      label.textContent = item.label;\n      const count = document.createElement(\"span\");\n      count.className = \"top-questions-count\";\n      count.textContent = item.count;\n      li.appendChild(label);\n      li.appendChild(count);\n      list.appendChild(li);\n    });\n    card.appendChild(list);\n    return card;\n  }\n\n  function renderTopQuestionColumn(title, labels, counts = [], limit, tone) {\n    const column = document.createElement(\"div\");\n    column.className = \"top-questions-column\";\n    if (tone === \"positive\") {\n      column.classList.add(\"top-questions-positive\");\n    } else if (tone === \"negative\") {\n      column.classList.add(\"top-questions-negative\");\n    }\n\n    const heading = document.createElement(\"h4\");\n    heading.textContent = title;\n    column.appendChild(heading);\n\n    const items = buildTopQuestionList(labels, counts, limit);\n    if (!items.length) {\n      const empty = document.createElement(\"p\");\n      empty.className = \"note\";\n      empty.textContent = \"Nessuna risposta.\";\n      column.appendChild(empty);\n      return column;\n    }\n\n    const list = document.createElement(\"ol\");\n    list.className = \"top-questions-items\";\n    items.forEach((item) => {\n      const li = document.createElement(\"li\");\n      li.className = \"top-questions-item\";\n      const label = document.createElement(\"span\");\n      label.textContent = item.label;\n      const count = document.createElement(\"span\");\n      count.className = \"top-questions-count\";\n      count.textContent = item.count;\n      li.appendChild(label);\n      li.appendChild(count);\n      list.appendChild(li);\n    });\n    column.appendChild(list);\n\n    return column;\n  }\n\n  function buildTopQuestionList(labels, counts, limit) {\n    return labels\n      .map((label, index) => ({ label, count: counts[index] || 0, index }))\n      .filter((item) => item.count > 0)\n      .sort((a, b) => (b.count === a.count ? a.index - b.index : b.count - a.count))\n      .slice(0, limit);\n  }\n\n  function buildTopRecipientsList(names, matrixByAthlete, questionIndex, limit) {\n    return names\n      .map((name, index) => ({\n        label: name,\n        count: (matrixByAthlete[index] || [])[questionIndex] || 0,\n        index\n      }))\n      .filter((item) => item.count > 0)\n      .sort((a, b) => (b.count === a.count ? a.index - b.index : b.count - a.count))\n      .slice(0, limit);\n  }\n\n  function parseList(text) {\n    return String(text || \"\")\n      .split(/\\r?\\n/)\n      .map((line) => line.trim())\n      .filter(Boolean);\n  }\n\n  function titleCaseName(value) {\n    return String(value || \"\")\n      .trim()\n      .split(/\\s+/)\n      .map((part) => {\n        if (!part) {\n          return \"\";\n        }\n        const lower = part.toLowerCase();\n        return lower.charAt(0).toUpperCase() + lower.slice(1);\n      })\n      .join(\" \");\n  }\n\n  function extractInlineCategory(text, fallback) {\n    const raw = String(text || \"\");\n    const match = raw.match(/^\\s*\\[(Tecniche|Attitudinali|Sociali)\\]\\s*/i);\n    if (!match) {\n      return { category: fallback, question: raw.trim() };\n    }\n    const lowered = match[1].toLowerCase();\n    const category = lowered.startsWith(\"tec\")\n      ? \"Tecniche\"\n      : lowered.startsWith(\"att\")\n        ? \"Attitudinali\"\n        : \"Sociali\";\n    const question = raw.slice(match[0].length).trim();\n    return { category, question: question || raw.trim() };\n  }\n\n  function parseTeamweaveQuestions(text, categories) {\n    const lines = parseList(text);\n    const pos = [];\n    const neg = [];\n    lines.forEach((line, index) => {\n      const current = line.trim();\n      if (!current) {\n        return;\n      }\n      const pairIndex = Math.floor(index / 2);\n      const category = categories[pairIndex] || \"Tecniche\";\n      const question = `[${category}] ${current}`;\n      if (index % 2 === 0) {\n        pos.push(question);\n      } else {\n        neg.push(question);\n      }\n    });\n    return { pos, neg };\n  }\n\n  function buildTeamweaveFormScript(players, questions, options) {\n    const { title, limit } = options;\n    const formTitle = title || \"Test TeamWeave\";\n    const description = buildTeamweaveDescription(limit);\n    const lines = [\n      \"function buildTeamWeaveForm() {\",\n      `  var form = FormApp.create(\"${escapeQuotes(formTitle)}\");`,\n      `  form.setDescription(\"${escapeQuotes(description)}\");`,\n      `  var players = [${players.map((name) => `\"${escapeQuotes(name)}\"`).join(\", \")}];`,\n      \"  var nameItem = form.addListItem();\",\n      \"  nameItem.setTitle(\\\"Seleziona il tuo nome\\\").setChoiceValues(players).setRequired(true);\"\n    ];\n\n    const max = Math.max(questions.pos.length, questions.neg.length);\n    for (let i = 0; i < max; i += 1) {\n      if (questions.pos[i]) {\n        lines.push(\"  var item = form.addCheckboxItem();\");\n        lines.push(`  item.setTitle(\"${escapeQuotes(questions.pos[i])}\").setChoiceValues(players).setRequired(false);`);\n        lines.push(`  item.setValidation(FormApp.createCheckboxValidation().requireSelectAtMost(${limit}).build());`);\n      }\n      if (questions.neg[i]) {\n        lines.push(\"  var item = form.addCheckboxItem();\");\n        lines.push(`  item.setTitle(\"${escapeQuotes(questions.neg[i])}\").setChoiceValues(players).setRequired(false);`);\n        lines.push(`  item.setValidation(FormApp.createCheckboxValidation().requireSelectAtMost(${limit}).build());`);\n      }\n    }\n\n    lines.push(\"  Logger.log(\\\"Form creato: \\\" + form.getEditUrl());\");\n    lines.push(\"}\");\n    return lines.join(\"\\n\");\n  }\n\n  function buildTeamweaveDescription(limit) {\n    const max = Number.isFinite(limit) ? limit : 3;\n    return [\n      \"Questo questionario serve a capire meglio le relazioni, la comunicazione e la coesione all\u2019interno della squadra. Le tue risposte aiuteranno l\u2019allenatore a conoscere il gruppo e a migliorare il clima di squadra, l\u2019organizzazione e la collaborazione tra compagne.\",\n      \"\",\n      \"\u2022 Non ci sono risposte giuste o sbagliate: rispondi con sincerit\u00e0.\",\n      \"\u2022 Nessuno oltre all\u2019allenatore legger\u00e0 le risposte, e non verranno mai condivise con la squadra.\",\n      \"\u2022 Non si pu\u00f2 rispondere con \u201ctutte\u201d: scegli le migliori \" + max + \" (o le prime \" + max + \" che ti vengono in mente).\",\n      \"\u2022 Non vi preoccupate di escludere qualcuno: mettete le prime \" + max + \" persone che vi vengono in mente.\",\n      \"\u2022 Potete mettere da 0 a \" + max + \" risposte. Nelle domande positive \u00e8 importante sforzarsi di mettere \" + max + \" risposte (a meno che proprio non ci siano).\",\n      \"\u2022 Siate oggettive nelle domande puramente tecniche (es. \u201cchi sceglieresti per fare una squadra forte\u201d).\",\n      \"\u2022 Nessuno sapr\u00e0 le vostre risposte oltre all\u2019allenatore: siate sincere.\",\n      \"\u2022 Non ha ovviamente senso votare dei non ricevitori su una domanda di ricezione, eccetto rari casi, cos\u00ec come non ha ovviamente senso votare i liberi su domande di battuta o attacco\",\n      \"\u2022 Non potete auto-votarvi.\"\n    ].join(\"\\n\");\n  }\n\n  async function initializeDefaultQuestionSets() {\n    populateQuestionSetSelect(DEFAULT_QUESTION_SETS);\n    await discoverQuestionSets();\n    const preferredUrl = getStoredQuestionSetChoice() || DEFAULT_QUESTION_SETS[0]?.url;\n    if (preferredUrl) {\n      await loadQuestionSetFromUrl(preferredUrl, { silent: true, persistChoice: false });\n    }\n  }\n\n  async function discoverQuestionSets() {\n    try {\n      const response = await fetch(QUESTION_SETS_DIR, { cache: \"no-store\" });\n      if (!response.ok) {\n        return;\n      }\n      const html = await response.text();\n      const discovered = extractQuestionSetLinks(html);\n      if (discovered.length) {\n        populateQuestionSetSelect(discovered);\n      }\n    } catch (error) {\n      return;\n    }\n  }\n\n  function extractQuestionSetLinks(html) {\n    const parser = new DOMParser();\n    const doc = parser.parseFromString(html, \"text/html\");\n    const baseUrl = new URL(QUESTION_SETS_DIR, location.href);\n    const discovered = Array.from(doc.querySelectorAll(\"a[href]\"))\n      .map((link) => link.getAttribute(\"href\") || \"\")\n      .filter((href) => href.toLowerCase().endsWith(\".txt\"))\n      .map((href) => {\n        const url = new URL(href, baseUrl);\n        const fileName = decodeURIComponent(url.pathname.split(\"/\").pop() || href);\n        return {\n          name: fileName.replace(/\\.txt$/i, \"\"),\n          url: `${QUESTION_SETS_DIR}${encodeURIComponent(fileName)}`\n        };\n      });\n    const byUrl = new Map();\n    DEFAULT_QUESTION_SETS.concat(discovered).forEach((set) => {\n      byUrl.set(normalizeQuestionSetUrl(set.url), set);\n    });\n    return Array.from(byUrl.values()).sort((a, b) => a.name.localeCompare(b.name, \"it\"));\n  }\n\n  function normalizeQuestionSetUrl(url) {\n    try {\n      const parsed = new URL(url, location.href);\n      return decodeURIComponent(parsed.pathname).toLowerCase();\n    } catch (error) {\n      return String(url || \"\").replace(/%20/g, \" \").toLowerCase();\n    }\n  }\n\n  function populateQuestionSetSelect(sets) {\n    if (!twQuestionSetSelect) {\n      return;\n    }\n    const selected = twQuestionSetSelect.value || getStoredQuestionSetChoice() || DEFAULT_QUESTION_SETS[0]?.url || \"\";\n    twQuestionSetSelect.textContent = \"\";\n    sets.forEach((set) => {\n      const option = document.createElement(\"option\");\n      option.value = set.url;\n      option.textContent = set.name;\n      twQuestionSetSelect.appendChild(option);\n    });\n    if (sets.some((set) => set.url === selected)) {\n      twQuestionSetSelect.value = selected;\n    } else if (sets[0]) {\n      twQuestionSetSelect.value = sets[0].url;\n    }\n  }\n\n  function getStoredQuestionSetChoice() {\n    try {\n      return localStorage.getItem(QUESTION_SET_CHOICE_KEY);\n    } catch (error) {\n      return null;\n    }\n  }\n\n  function saveQuestionSetChoice(url) {\n    try {\n      localStorage.setItem(QUESTION_SET_CHOICE_KEY, url);\n    } catch (error) {\n      return;\n    }\n  }\n\n  function getQuestionSetName(url) {\n    const option = Array.from(twQuestionSetSelect?.options || []).find((entry) => entry.value === url);\n    if (option) {\n      return option.textContent || url;\n    }\n    const fallback = DEFAULT_QUESTION_SETS.find((entry) => entry.url === url);\n    return fallback?.name || decodeURIComponent(url.split(\"/\").pop() || \"Set domande\").replace(/\\.txt$/i, \"\");\n  }\n\n  async function loadQuestionSetFromUrl(url, options = {}) {\n    const { silent = false, persistChoice = true } = options;\n    try {\n      const response = await fetch(url, { cache: \"no-store\" });\n      if (!response.ok) {\n        throw new Error(\"Set domande non trovato.\");\n      }\n      const text = await response.text();\n      applyQuestionSetText(text, getQuestionSetName(url));\n      if (persistChoice) {\n        saveQuestionSetChoice(url);\n      }\n      if (!silent) {\n        setGeneratorStatus(`Set domande caricato: ${getQuestionSetName(url)}.`);\n      }\n      return true;\n    } catch (error) {\n      if (!silent) {\n        setGeneratorStatus(error.message || \"Impossibile caricare il set domande.\", true);\n      }\n      return false;\n    }\n  }\n\n  function applyQuestionSetText(text, name) {\n    const lines = parseList(text);\n    if (!lines.length) {\n      throw new Error(\"File domande vuoto.\");\n    }\n    twFormQuestions.value = lines.join(\"\\n\");\n    twFormQuestions.dispatchEvent(new Event(\"input\"));\n    setGeneratorStatus(`${name || \"Set domande\"}: ${lines.length} domande caricate.`);\n  }\n\n  function setGeneratorStatus(message, isError) {\n    if (!twQuestionSetStatus) {\n      return;\n    }\n    twQuestionSetStatus.textContent = message;\n    twQuestionSetStatus.classList.toggle(\"error\", Boolean(isError));\n  }\n\n  function initTeamweaveFormGenerator() {\n    if (!twFormTitle || !twFormPlayers || !twFormQuestions) {\n      return;\n    }\n\n    function getCategorySelections() {\n      if (!twFormCategories) {\n        return [];\n      }\n      const selections = [];\n      const rows = Array.from(twFormCategories.querySelectorAll(\".tw-category-row\"));\n      rows.forEach((row) => {\n        const checked = row.querySelector(\"input[type=\\\"radio\\\"]:checked\");\n        if (checked) {\n          selections.push(checked.value);\n        }\n      });\n      return selections;\n    }\n\n    function renderCategorySelectors() {\n      if (!twFormCategories) {\n        return;\n      }\n      const lines = parseList(twFormQuestions.value);\n      const pairCount = Math.ceil(lines.length / 2);\n      const prev = getCategorySelections();\n      const detected = [];\n      for (let i = 0; i < pairCount; i += 1) {\n        const first = extractInlineCategory(lines[i * 2] || \"\", null);\n        const second = extractInlineCategory(lines[i * 2 + 1] || \"\", null);\n        detected.push(first.category || second.category || null);\n      }\n      twFormCategories.innerHTML = \"\";\n      for (let i = 0; i < pairCount; i += 1) {\n        const row = document.createElement(\"div\");\n        row.className = \"tw-category-row\";\n        const label = document.createElement(\"span\");\n        label.className = \"tw-category-label\";\n        const first = lines[i * 2] || \"\";\n        const second = lines[i * 2 + 1] || \"\";\n        if (second) {\n          label.innerHTML = `<strong>${escapeHtml(first)}</strong><span class=\"tw-category-sep\"> / </span>${escapeHtml(second)}`;\n        } else {\n          label.textContent = first || `Domanda ${i * 2 + 1}`;\n        }\n        row.appendChild(label);\n\n        const options = document.createElement(\"div\");\n        options.className = \"tw-category-options\";\n        [\"Tecniche\", \"Attitudinali\", \"Sociali\"].forEach((value) => {\n          const radioLabel = document.createElement(\"label\");\n          radioLabel.className = \"tw-category-option\";\n          const input = document.createElement(\"input\");\n          input.type = \"radio\";\n          input.name = `tw-cat-${i}`;\n          input.value = value;\n          const preferred = prev[i] || detected[i] || \"Tecniche\";\n          if (preferred === value) {\n            input.checked = true;\n          }\n          radioLabel.appendChild(input);\n          radioLabel.appendChild(document.createTextNode(value));\n          options.appendChild(radioLabel);\n        });\n        row.appendChild(options);\n        twFormCategories.appendChild(row);\n      }\n    }\n\n    function renderPreview(questions) {\n      const items = [];\n      questions.pos.forEach((q) => items.push(`\u2705 ${q}`));\n      questions.neg.forEach((q) => items.push(`\u274c ${q}`));\n      if (!items.length) {\n        twFormPreview.innerHTML = \"<p class=\\\"note\\\">Nessuna domanda rilevata.</p>\";\n        return;\n      }\n      twFormPreview.innerHTML = items.map((q) => `<div class=\"question\">${escapeHtml(q)}</div>`).join(\"\");\n    }\n\n    function convert() {\n      const players = parseList(twFormPlayers.value).map(titleCaseName).filter(Boolean);\n      if (!players.length) {\n        twFormOutput.textContent = \"Inserisci almeno una giocatrice.\";\n        twFormPreview.innerHTML = \"\";\n        return;\n      }\n      const lines = parseList(twFormQuestions.value);\n      if (lines.length % 2 !== 0) {\n        twFormOutput.textContent = \"Le domande devono essere in numero pari (positiva + negativa).\";\n        twFormPreview.innerHTML = \"\";\n        return;\n      }\n      const limit = Number(twFormLimit?.value) || 1;\n      const categories = getCategorySelections();\n      const questions = parseTeamweaveQuestions(\n        lines.map((line) => extractInlineCategory(line, \"Tecniche\").question).join(\"\\n\"),\n        categories\n      );\n      latestTeamweaveScript = buildTeamweaveFormScript(players, questions, {\n        title: twFormTitle.value,\n        limit\n      });\n      twFormOutput.textContent = latestTeamweaveScript;\n      renderPreview(questions);\n    }\n\n    function copyScript() {\n      if (!latestTeamweaveScript) {\n        convert();\n      }\n      if (!latestTeamweaveScript) {\n        return;\n      }\n      navigator.clipboard?.writeText(latestTeamweaveScript).then(() => {\n        twFormOutput.textContent = `${latestTeamweaveScript}\\n// Copiato negli appunti.`;\n      }).catch(() => {\n        twFormOutput.textContent = `${latestTeamweaveScript}\\n// Copia non riuscita.`;\n      });\n    }\n\n    function downloadScript() {\n      if (!latestTeamweaveScript) {\n        convert();\n      }\n      if (!latestTeamweaveScript) {\n        return;\n      }\n      const blob = new Blob([latestTeamweaveScript], { type: \"text/plain\" });\n      const url = URL.createObjectURL(blob);\n      const a = document.createElement(\"a\");\n      a.href = url;\n      a.download = \"teamweave-form.gs\";\n      document.body.appendChild(a);\n      a.click();\n      a.remove();\n      URL.revokeObjectURL(url);\n    }\n\n    twFormQuestions.addEventListener(\"input\", renderCategorySelectors);\n    renderCategorySelectors();\n    initializeDefaultQuestionSets();\n\n    twFormConvert?.addEventListener(\"click\", convert);\n    twFormCopy?.addEventListener(\"click\", copyScript);\n    twFormDownload?.addEventListener(\"click\", downloadScript);\n    twQuestionSetLoad?.addEventListener(\"click\", async () => {\n      const selectedUrl = twQuestionSetSelect?.value;\n      if (!selectedUrl) {\n        setGeneratorStatus(\"Nessun set domande disponibile.\", true);\n        return;\n      }\n      await loadQuestionSetFromUrl(selectedUrl, { silent: false, persistChoice: true });\n    });\n    twQuestionSetSelect?.addEventListener(\"change\", async () => {\n      const selectedUrl = twQuestionSetSelect.value;\n      if (selectedUrl) {\n        await loadQuestionSetFromUrl(selectedUrl, { silent: false, persistChoice: true });\n      }\n    });\n    twQuestionFileInput?.addEventListener(\"change\", async (event) => {\n      const [file] = Array.from(event.target.files || []);\n      if (!file) {\n        return;\n      }\n      try {\n        const text = await readFile(file);\n        applyQuestionSetText(text, file.name);\n      } catch (error) {\n        setGeneratorStatus(error.message || \"Impossibile leggere il file domande.\", true);\n      } finally {\n        event.target.value = \"\";\n      }\n    });\n    twFormDownloadQuestions?.addEventListener(\"click\", () => {\n      const lines = parseList(twFormQuestions.value);\n      if (!lines.length) {\n        twFormOutput.textContent = \"Inserisci almeno una domanda.\";\n        return;\n      }\n      const categories = getCategorySelections();\n      const tagged = lines.map((line, index) => {\n        const pairIndex = Math.floor(index / 2);\n        const category = categories[pairIndex] || \"Tecniche\";\n        const cleaned = extractInlineCategory(line, category).question;\n        return `[${category}] ${cleaned}`;\n      }).join(\"\\n\");\n      const blob = new Blob([tagged], { type: \"text/plain\" });\n      const url = URL.createObjectURL(blob);\n      const a = document.createElement(\"a\");\n      a.href = url;\n      a.download = \"teamweave-domande.txt\";\n      document.body.appendChild(a);\n      a.click();\n      a.remove();\n      URL.revokeObjectURL(url);\n    });\n  }\n\n  function buildResponsesData(analysis) {\n    const nameIndex = findNameColumn(analysis.headers);\n    const firstQuestionIndex = nameIndex + 1;\n    const data = [];\n\n    analysis.rows.forEach((row) => {\n      const name = row[nameIndex] || \"Senza nome\";\n      const groups = [];\n      const counts = { positive: 0, negative: 0 };\n\n      const grouped = {\n        Tecniche: [],\n        Attitudinali: [],\n        Sociali: [],\n        Altro: []\n      };\n\n      analysis.questionMeta.forEach((meta, idx) => {\n        const answer = row[firstQuestionIndex + idx] || \"\";\n        const category = meta.category || \"Altro\";\n        const sentiment = meta.positive ? \"positive\" : \"negative\";\n        grouped[category].push({ question: meta.question, answer, sentiment });\n        if (meta.positive) {\n          counts.positive += answer ? 1 : 0;\n        } else {\n          counts.negative += answer ? 1 : 0;\n        }\n      });\n\n      Object.keys(grouped).forEach((category) => {\n        const items = grouped[category];\n        if (!items.length) {\n          return;\n        }\n        groups.push({\n          title: category,\n          count: items.length,\n          items\n        });\n      });\n\n      data.push({\n        name,\n        groups,\n        counts\n      });\n    });\n\n    return data;\n  }\n\n  function renderNetworkSection({ title, note, names, matrix, strengthMatrix, nodePalette, edgePalette, toggleId, nodeColors, nodeGroups }) {\n    const section = document.createElement(\"div\");\n    const heading = document.createElement(\"h2\");\n    heading.textContent = title;\n    section.appendChild(heading);\n\n    const noteEl = document.createElement(\"p\");\n    noteEl.className = \"note\";\n    noteEl.textContent = note;\n    section.appendChild(noteEl);\n\n    const controls = document.createElement(\"div\");\n    controls.className = \"note\";\n    const label = document.createElement(\"label\");\n    label.style.display = \"inline-flex\";\n    label.style.gap = \"0.5rem\";\n    label.style.alignItems = \"center\";\n    const toggle = document.createElement(\"input\");\n    toggle.type = \"checkbox\";\n    toggle.checked = true;\n    if (toggleId) toggle.id = toggleId;\n    const text = document.createElement(\"span\");\n    text.textContent = \"Colora i legami in base alla forza\";\n    label.appendChild(toggle);\n    label.appendChild(text);\n    controls.appendChild(label);\n    section.appendChild(controls);\n\n    const legendStats = getNetworkLegendStats(names, matrix, strengthMatrix);\n    const legend = document.createElement(\"div\");\n    legend.className = \"network-legend\";\n    const nodeLegend = document.createElement(\"div\");\n    nodeLegend.className = \"legend-row\";\n    nodeLegend.innerHTML = `<span>Nodi</span><div class=\"legend-bar\" style=\"background: linear-gradient(90deg, ${nodePalette[0]}, ${nodePalette[1]}, ${nodePalette[2]});\"></div><span class=\"legend-range\">${legendStats.minDegree} \u2192 ${legendStats.maxDegree}</span>`;\n    const edgeLegend = document.createElement(\"div\");\n    edgeLegend.className = \"legend-row\";\n    edgeLegend.innerHTML = `<span>Archi</span><div class=\"legend-bar\" style=\"background: linear-gradient(90deg, ${edgePalette[0]}, ${edgePalette[1]});\"></div><span class=\"legend-range\">${legendStats.minStrength} \u2192 ${legendStats.maxStrength}</span>`;\n    legend.appendChild(nodeLegend);\n    legend.appendChild(edgeLegend);\n    section.appendChild(legend);\n\n    const network = document.createElement(\"div\");\n    network.className = \"network\";\n\n    const canvas = document.createElement(\"canvas\");\n    canvas.width = 900;\n    canvas.height = 520;\n    network.appendChild(canvas);\n\n    section.appendChild(network);\n    initNetwork(\n      canvas,\n      names,\n      matrix,\n      strengthMatrix,\n      toggle,\n      {\n        nodePalette,\n        edgePalette,\n        nodeColors,\n        nodeGroups\n      }\n    );\n\n    const state = canvas._networkState;\n    const playerLabel = document.createElement(\"label\");\n    playerLabel.textContent = \"Giocatrice \";\n    const playerSelect = document.createElement(\"select\");\n    playerSelect.add(new Option(\"Tutta la squadra\", \"\"));\n    names.forEach((name, index) => playerSelect.add(new Option(name, String(index))));\n    playerLabel.appendChild(playerSelect);\n    const filterLabel = document.createElement(\"label\");\n    filterLabel.textContent = \"Forza minima dei legami \";\n    const filter = document.createElement(\"input\");\n    filter.type = \"range\";\n    filter.min = \"0\";\n    filter.max = String(Math.max(0, state.strengthRange.max));\n    filter.step = \"any\";\n    filter.value = \"0\";\n    const output = document.createElement(\"output\");\n    filterLabel.append(filter, output);\n    const reset = document.createElement(\"button\");\n    reset.type = \"button\";\n    reset.textContent = \"Ripristina vista\";\n    controls.className = \"network-controls\";\n    controls.append(playerLabel, filterLabel, reset);\n    const details = document.createElement(\"p\");\n    details.className = \"note network-details\";\n    details.setAttribute(\"aria-live\", \"polite\");\n    section.appendChild(details);\n    canvas.setAttribute(\"aria-label\", \"Grafo delle relazioni. Usa l\u2019elenco Giocatrice per selezionare anche da tastiera.\");\n    state.onSelectionChange = () => {\n      playerSelect.value = state.selectedIndex === null ? \"\" : String(state.selectedIndex);\n      output.textContent = formatNumber(state.minStrength);\n      const visible = state.edges.filter((_, index) => state.strengths[index] >= state.minStrength);\n      const links = visible.filter(([a, b]) => a === state.selectedIndex || b === state.selectedIndex);\n      details.textContent = state.selectedIndex === null\n        ? `${visible.length} di ${state.edges.length} legami visibili. Clicca una giocatrice per evidenziare i suoi collegamenti; trascinala per spostarla.`\n        : `${names[state.selectedIndex]} \u00b7 ${links.length} collegamenti visibili: ${links.map(([a, b]) => names[a === state.selectedIndex ? b : a]).join(\", \") || \"nessuno\"}. Clicca sullo sfondo per tornare alla squadra.`;\n      drawNetwork(canvas.getContext(\"2d\"), state);\n    };\n    playerSelect.addEventListener(\"change\", () => {\n      state.selectedIndex = playerSelect.value === \"\" ? null : Number(playerSelect.value);\n      state.onSelectionChange();\n    });\n    filter.addEventListener(\"input\", () => {\n      state.minStrength = Number(filter.value);\n      state.onSelectionChange();\n    });\n    reset.addEventListener(\"click\", () => {\n      state.selectedIndex = null;\n      state.minStrength = 0;\n      filter.value = \"0\";\n      layoutGraph(state.nodes, state.edges, state.width, state.height);\n      state.onSelectionChange();\n    });\n    state.onSelectionChange();\n    return section;\n  }\n\n  function initNetwork(canvas, names, matrix, strengthMatrix, toggleEl, config) {\n    const ctx = canvas.getContext(\"2d\");\n    const width = canvas.width;\n    const height = canvas.height;\n\n    const state = createNetworkState(names, matrix, strengthMatrix, width, height, config);\n    canvas._networkState = state;\n    drawNetwork(ctx, state);\n    attachNetworkHandlers(canvas);\n    attachNetworkToggle(canvas, toggleEl);\n    // Match the drawing surface to the displayed size. CSS resizing alone\n    // stretches circles or shrinks names, especially in comparisons and on phones.\n    if (typeof ResizeObserver === \"function\") {\n      const observer = new ResizeObserver(entries => {\n        if (!canvas.isConnected) { observer.disconnect(); return; }\n        const { width: nextWidth, height: nextHeight } = entries[0].contentRect;\n        if (nextWidth <= 0 || nextHeight <= 0) return;\n        const ratio = window.devicePixelRatio || 1;\n        const sizeChanged = Math.abs(state.width - nextWidth) > 1 || Math.abs(state.height - nextHeight) > 1;\n        state.width = nextWidth;\n        state.height = nextHeight;\n        if (sizeChanged) layoutGraph(state.nodes, state.edges, nextWidth, nextHeight);\n        canvas.width = Math.round(nextWidth * ratio);\n        canvas.height = Math.round(nextHeight * ratio);\n        ctx.setTransform(ratio, 0, 0, ratio, 0, 0);\n        drawNetwork(ctx, state);\n      });\n      observer.observe(canvas);\n    }\n  }\n\n  function getNetworkLegendStats(names, matrix, strengthMatrix) {\n    const edges = [];\n    const strengths = [];\n    for (let i = 0; i < matrix.length; i += 1) {\n      for (let j = i + 1; j < matrix.length; j += 1) {\n        if (matrix[i][j] > 0) {\n          edges.push([i, j]);\n          strengths.push(strengthMatrix?.[i]?.[j] || 0);\n        }\n      }\n    }\n    const nodeWeights = sumRows(matrix);\n    const minDegree = nodeWeights.length ? Math.min(...nodeWeights) : 0;\n    const maxDegree = nodeWeights.length ? Math.max(...nodeWeights) : 0;\n    const strengthRange = minMaxArray(strengths);\n    return {\n      minDegree,\n      maxDegree,\n      minStrength: formatNumber(strengthRange.min),\n      maxStrength: formatNumber(strengthRange.max)\n    };\n  }\n\n  function createNetworkState(names, matrix, strengthMatrix, width, height, config) {\n    const nodes = names.map((name) => ({ name, x: 0, y: 0 }));\n    const edges = [];\n    const strengths = [];\n    for (let i = 0; i < matrix.length; i += 1) {\n      for (let j = i + 1; j < matrix.length; j += 1) {\n        if (matrix[i][j] > 0) {\n          edges.push([i, j]);\n          strengths.push(strengthMatrix?.[i]?.[j] || 0);\n        }\n      }\n    }\n\n    layoutGraph(nodes, edges, width, height);\n\n    const nodeWeights = sumRows(matrix);\n    const maxWeight = Math.max(...nodeWeights, 1);\n\n    const strengthRange = minMaxArray(strengths);\n    return {\n      nodes,\n      edges,\n      strengths,\n      strengthRange,\n      nodeWeights,\n      maxWeight,\n      width,\n      height,\n      dragIndex: null,\n      selectedIndex: null,\n      minStrength: 0,\n      showStrength: true,\n      nodeColors: config?.nodeColors,\n      nodeGroups: config?.nodeGroups,\n      nodePalette: config?.nodePalette || PALETTE.network,\n      edgePalette: config?.edgePalette || [\"#d5d8dc\", \"#1a9850\"]\n    };\n  }\n\n  function drawNetwork(ctx, state) {\n    const { nodes, edges, nodeWeights, maxWeight, width, height, strengths, strengthRange, showStrength, nodePalette, edgePalette } = state;\n    ctx.clearRect(0, 0, width, height);\n    ctx.lineWidth = 1.2;\n\n    const neighbors = new Set([state.selectedIndex]);\n    edges.forEach(([i, j], idx) => {\n      if (strengths[idx] >= state.minStrength && (i === state.selectedIndex || j === state.selectedIndex)) {\n        neighbors.add(i);\n        neighbors.add(j);\n      }\n    });\n    edges.forEach(([i, j], idx) => {\n      if (strengths[idx] < state.minStrength) return;\n      const focused = state.selectedIndex === null || i === state.selectedIndex || j === state.selectedIndex;\n      ctx.globalAlpha = focused ? 1 : 0.08;\n      ctx.lineWidth = state.selectedIndex !== null && focused ? 3 : 1.2;\n      if (showStrength) {\n        const value = strengths[idx] || 0;\n        const t = strengthRange.min === strengthRange.max ? 0 : (value - strengthRange.min) / (strengthRange.max - strengthRange.min);\n        ctx.strokeStyle = interpolateBi(edgePalette, t);\n      } else {\n        ctx.strokeStyle = \"rgba(0, 0, 0, 0.2)\";\n      }\n      if (state.edgeDeltas?.[idx]) {\n        ctx.strokeStyle = state.edgeDeltas[idx] > 0 ? \"#1769aa\" : \"#c06511\";\n        ctx.lineWidth = 3.5;\n      }\n      ctx.beginPath();\n      ctx.moveTo(nodes[i].x, nodes[i].y);\n      ctx.lineTo(nodes[j].x, nodes[j].y);\n      ctx.stroke();\n    });\n\n    nodes.forEach((node, idx) => {\n      const focused = state.selectedIndex === null || neighbors.has(idx);\n      ctx.globalAlpha = focused ? 1 : 0.18;\n      ctx.filter = focused ? \"none\" : \"blur(2px)\";\n      const weight = nodeWeights[idx] || 0;\n      const radius = 8 + (weight / maxWeight) * 16;\n      const t = maxWeight === 0 ? 0 : weight / maxWeight;\n      const color = state.nodeColors?.[idx] || interpolateTri(nodePalette, t);\n\n      ctx.beginPath();\n      ctx.fillStyle = color;\n      ctx.strokeStyle = \"#111\";\n      ctx.lineWidth = idx === state.selectedIndex ? 4 : 1.2;\n      ctx.arc(node.x, node.y, radius, 0, Math.PI * 2);\n      ctx.fill();\n      ctx.stroke();\n\n      ctx.fillStyle = \"#1c201a\";\n      ctx.font = \"12px Trebuchet MS\";\n      ctx.textAlign = \"center\";\n      const group = state.nodeGroups?.[idx];\n      const label = group == null ? node.name : `${node.name} \u00b7 C${group + 1}`;\n      ctx.fillText(label, node.x, node.y - radius - 6);\n    });\n    ctx.globalAlpha = 1;\n    ctx.filter = \"none\";\n  }\n\n  function attachNetworkHandlers(canvas) {\n    const state = canvas._networkState;\n    if (!state || canvas._networkHandlersAttached) {\n      return;\n    }\n    canvas._networkHandlersAttached = true;\n    const ctx = canvas.getContext(\"2d\");\n\n    const getPointer = (event) => {\n      const rect = canvas.getBoundingClientRect();\n      return {\n        x: ((event.clientX - rect.left) / rect.width) * state.width,\n        y: ((event.clientY - rect.top) / rect.height) * state.height\n      };\n    };\n\n    const findNodeAt = (x, y) => {\n      for (let i = state.nodes.length - 1; i >= 0; i -= 1) {\n        const node = state.nodes[i];\n        const degree = state.nodeWeights[i];\n        const radius = 8 + (degree / state.maxWeight) * 16;\n        const dist = Math.hypot(node.x - x, node.y - y);\n        if (dist <= radius + 6) {\n          return i;\n        }\n      }\n      return null;\n    };\n\n    const onDown = (event) => {\n      const { x, y } = getPointer(event);\n      const idx = findNodeAt(x, y);\n      state.pointerStart = { x, y, idx };\n      state.pointerMoved = false;\n      canvas.setPointerCapture(event.pointerId);\n      if (idx !== null) {\n        state.dragIndex = idx;\n        state.dragOffset = { x: state.nodes[idx].x - x, y: state.nodes[idx].y - y };\n      }\n    };\n\n    const onMove = (event) => {\n      if (state.dragIndex === null) {\n        return;\n      }\n      const { x, y } = getPointer(event);\n      if (Math.hypot(x - state.pointerStart.x, y - state.pointerStart.y) > 5) state.pointerMoved = true;\n      const node = state.nodes[state.dragIndex];\n      node.x = Math.min(state.width - 20, Math.max(20, x + state.dragOffset.x));\n      node.y = Math.min(state.height - 20, Math.max(20, y + state.dragOffset.y));\n      drawNetwork(ctx, state);\n    };\n\n    const onUp = (event) => {\n      if (event.type !== \"pointercancel\" && state.pointerStart && !state.pointerMoved) {\n        const idx = state.pointerStart.idx;\n        state.selectedIndex = state.selectedIndex === idx ? null : idx;\n        state.onSelectionChange?.();\n      }\n      state.dragIndex = null;\n      state.pointerStart = null;\n    };\n\n    canvas.addEventListener(\"pointerdown\", onDown);\n    canvas.addEventListener(\"pointermove\", onMove);\n    canvas.addEventListener(\"pointerup\", onUp);\n    canvas.addEventListener(\"pointercancel\", onUp);\n  }\n\n  function attachNetworkToggle(canvas, toggleEl) {\n    const state = canvas._networkState;\n    if (!state || !toggleEl) {\n      return;\n    }\n    toggleEl.addEventListener(\"change\", () => {\n      state.showStrength = toggleEl.checked;\n      const ctx = canvas.getContext(\"2d\");\n      drawNetwork(ctx, state);\n    });\n  }\n\n  function layoutGraph(nodes, edges, width, height) {\n    const n = nodes.length;\n    const centerX = width / 2;\n    const centerY = height / 2;\n    const radius = Math.min(width, height) / 3;\n\n    nodes.forEach((node, idx) => {\n      const angle = (Math.PI * 2 * idx) / n;\n      node.x = centerX + Math.cos(angle) * radius;\n      node.y = centerY + Math.sin(angle) * radius;\n    });\n\n    const area = width * height;\n    const k = Math.sqrt(area / n);\n\n    for (let step = 0; step < 250; step += 1) {\n      const disp = nodes.map(() => ({ x: 0, y: 0 }));\n\n      for (let i = 0; i < n; i += 1) {\n        for (let j = i + 1; j < n; j += 1) {\n          const dx = nodes[i].x - nodes[j].x;\n          const dy = nodes[i].y - nodes[j].y;\n          const dist = Math.hypot(dx, dy) || 0.001;\n          const force = (k * k) / dist;\n          const offsetX = (dx / dist) * force;\n          const offsetY = (dy / dist) * force;\n          disp[i].x += offsetX;\n          disp[i].y += offsetY;\n          disp[j].x -= offsetX;\n          disp[j].y -= offsetY;\n        }\n      }\n\n      edges.forEach(([i, j]) => {\n        const dx = nodes[i].x - nodes[j].x;\n        const dy = nodes[i].y - nodes[j].y;\n        const dist = Math.hypot(dx, dy) || 0.001;\n        const force = (dist * dist) / k;\n        const offsetX = (dx / dist) * force;\n        const offsetY = (dy / dist) * force;\n        disp[i].x -= offsetX;\n        disp[i].y -= offsetY;\n        disp[j].x += offsetX;\n        disp[j].y += offsetY;\n      });\n\n      nodes.forEach((node, idx) => {\n        node.x = Math.min(width - 40, Math.max(40, node.x + disp[idx].x * 0.02));\n        node.y = Math.min(height - 40, Math.max(40, node.y + disp[idx].y * 0.02));\n      });\n    }\n  }\n\n  function countReciprociPairs(matrix) {\n    let count = 0;\n    for (let i = 0; i < matrix.length; i += 1) {\n      for (let j = i + 1; j < matrix.length; j += 1) {\n        if (matrix[i][j] > 0) {\n          count += 1;\n        }\n      }\n    }\n    return count;\n  }\n\n  function formatNumber(value) {\n    if (!Number.isFinite(value)) {\n      return \"0\";\n    }\n    return value % 1 === 0 ? value.toString() : value.toFixed(2);\n  }\n\n  function formatPercent(value) {\n    if (!Number.isFinite(value)) {\n      return \"0%\";\n    }\n    const percent = value * 100;\n    const formatted = percent % 1 === 0 ? percent.toString() : percent.toFixed(1);\n    return `${formatted}%`;\n  }\n\n  function downloadCsv(csv) {\n    const blob = new Blob([csv], { type: \"text/csv;charset=utf-8\" });\n    const url = URL.createObjectURL(blob);\n    const link = document.createElement(\"a\");\n    link.href = url;\n    link.download = \"teamweave-data.csv\";\n    document.body.appendChild(link);\n    link.click();\n    link.remove();\n    URL.revokeObjectURL(url);\n  }\n\n  function downloadHtml(html, name) {\n    const safeName = (name || \"teamweave-analisi\").replace(/[^a-z0-9-_]+/gi, \"-\").toLowerCase();\n    const blob = new Blob([html], { type: \"text/html;charset=utf-8\" });\n    const url = URL.createObjectURL(blob);\n    const link = document.createElement(\"a\");\n    link.href = url;\n    link.download = `${safeName || \"teamweave-analisi\"}.html`;\n    document.body.appendChild(link);\n    link.click();\n    link.remove();\n    URL.revokeObjectURL(url);\n  }\n\n  function base64UrlEncode(text) {\n    const bytes = new TextEncoder().encode(text);\n    let binary = \"\";\n    bytes.forEach((b) => {\n      binary += String.fromCharCode(b);\n    });\n    const base64 = btoa(binary);\n    return base64.replace(/\\+/g, \"-\").replace(/\\//g, \"_\").replace(/=+$/, \"\");\n  }\n\n  function base64UrlEncodeBytes(bytes) {\n    let binary = \"\";\n    bytes.forEach((b) => {\n      binary += String.fromCharCode(b);\n    });\n    const base64 = btoa(binary);\n    return base64.replace(/\\+/g, \"-\").replace(/\\//g, \"_\").replace(/=+$/, \"\");\n  }\n\n  function base64UrlDecode(text) {\n    try {\n      const base64 = text.replace(/-/g, \"+\").replace(/_/g, \"/\");\n      const padded = base64.padEnd(base64.length + (4 - (base64.length % 4)) % 4, \"=\");\n      const binary = atob(padded);\n      const bytes = Uint8Array.from(binary, (char) => char.charCodeAt(0));\n      return new TextDecoder().decode(bytes);\n    } catch (error) {\n      setStatus(\"Link dati non valido.\", true);\n      return null;\n    }\n  }\n\n  function base64UrlDecodeBytes(text) {\n    try {\n      const base64 = text.replace(/-/g, \"+\").replace(/_/g, \"/\");\n      const padded = base64.padEnd(base64.length + (4 - (base64.length % 4)) % 4, \"=\");\n      const binary = atob(padded);\n      return Uint8Array.from(binary, (char) => char.charCodeAt(0));\n    } catch (error) {\n      return null;\n    }\n  }\n\n  function packCsvForLink(text) {\n    const { headers, rows } = parseCsv(text);\n    const nameIndex = findNameColumn(headers);\n    const names = [];\n    const nameMap = new Map();\n\n    const addName = (raw) => {\n      const normalized = normalizeName(raw || \"\");\n      if (!normalized) {\n        return;\n      }\n      if (!nameMap.has(normalized)) {\n        nameMap.set(normalized, names.length);\n        names.push(raw.trim());\n      }\n    };\n\n    rows.forEach((row) => {\n      addName(row[nameIndex] || \"\");\n    });\n\n    rows.forEach((row) => {\n      headers.forEach((_, idx) => {\n        if (idx === nameIndex) {\n          return;\n        }\n        splitNames(row[idx] || \"\").forEach(addName);\n      });\n    });\n\n    const bytes = [];\n    bytes.push(1);\n    writeVarint(headers.length, bytes);\n    headers.forEach((header) => writeString(header, bytes));\n    writeVarint(nameIndex, bytes);\n    writeVarint(names.length, bytes);\n    names.forEach((name) => writeString(name, bytes));\n    writeVarint(rows.length, bytes);\n\n    const questionCount = headers.length - 1;\n    rows.forEach((row) => {\n      const chooserKey = normalizeName(row[nameIndex] || \"\");\n      const chooserIndex = nameMap.has(chooserKey) ? nameMap.get(chooserKey) : names.length;\n      writeVarint(chooserIndex, bytes);\n      let answersWritten = 0;\n      headers.forEach((_, idx) => {\n        if (idx === nameIndex) {\n          return;\n        }\n        const picks = splitNames(row[idx] || \"\");\n        const indices = picks\n          .map((pick) => nameMap.get(normalizeName(pick)))\n          .filter((value) => Number.isInteger(value));\n        writeVarint(indices.length, bytes);\n        indices.forEach((value) => writeVarint(value, bytes));\n        answersWritten += 1;\n      });\n      if (answersWritten < questionCount) {\n        for (let i = answersWritten; i < questionCount; i += 1) {\n          writeVarint(0, bytes);\n        }\n      }\n    });\n\n    return new Uint8Array(bytes);\n  }\n\n  function decodePackedCsv(payload) {\n    if (!payload) {\n      return null;\n    }\n    if (!payload.startsWith(\"pack:\")) {\n      return payload;\n    }\n    try {\n      return unpackCsvFromLink(payload.slice(5));\n    } catch (error) {\n      setStatus(\"Link dati non valido.\", true);\n      return null;\n    }\n  }\n\n  function unpackCsvFromLink(payload) {\n    const data = JSON.parse(payload);\n    if (!data || data.v !== 1 || !Array.isArray(data.headers)) {\n      throw new Error(\"Formato link non valido.\");\n    }\n    const headers = data.headers;\n    const nameIndex = data.nameIndex;\n    const names = data.names || [];\n    const rows = data.rows || [];\n\n    const lines = [];\n    lines.push(headers.map(escapeCsvCell).join(\",\"));\n    rows.forEach((row) => {\n      const chooserIndex = row[0];\n      const answers = Array.isArray(row[1]) ? row[1] : [];\n      const cells = Array(headers.length).fill(\"\");\n      if (Number.isInteger(chooserIndex) && names[chooserIndex]) {\n        cells[nameIndex] = names[chooserIndex];\n      }\n      let answerIndex = 0;\n      for (let i = 0; i < headers.length; i += 1) {\n        if (i === nameIndex) {\n          continue;\n        }\n        const indices = answers[answerIndex] || [];\n        const picks = indices\n          .map((idx) => names[idx])\n          .filter(Boolean);\n        cells[i] = picks.join(\", \");\n        answerIndex += 1;\n      }\n      lines.push(cells.map(escapeCsvCell).join(\",\"));\n    });\n    return lines.join(\"\\n\");\n  }\n\n  function escapeCsvCell(value) {\n    const safe = value == null ? \"\" : String(value);\n    const escaped = safe.replace(/\"/g, '\"\"');\n    if (/[\",\\n\\r]/.test(escaped)) {\n      return `\"${escaped}\"`;\n    }\n    return escaped;\n  }\n\n  function unpackCsvFromBinary(bytes) {\n    if (!bytes || !bytes.length) {\n      return null;\n    }\n    let offset = 0;\n    const version = bytes[offset];\n    offset += 1;\n    if (version !== 1) {\n      throw new Error(\"Formato link non supportato.\");\n    }\n\n    const headerResult = readListOfStrings(bytes, offset);\n    const headers = headerResult.value;\n    offset = headerResult.offset;\n\n    const nameIndexResult = readVarint(bytes, offset);\n    const nameIndex = nameIndexResult.value;\n    offset = nameIndexResult.offset;\n\n    const namesResult = readListOfStrings(bytes, offset);\n    const names = namesResult.value;\n    offset = namesResult.offset;\n\n    const rowCountResult = readVarint(bytes, offset);\n    const rowCount = rowCountResult.value;\n    offset = rowCountResult.offset;\n\n    const questionCount = Math.max(headers.length - 1, 0);\n    const lines = [];\n    lines.push(headers.map(escapeCsvCell).join(\",\"));\n\n    for (let r = 0; r < rowCount; r += 1) {\n      const chooserResult = readVarint(bytes, offset);\n      const chooserIndex = chooserResult.value;\n      offset = chooserResult.offset;\n\n      const answers = [];\n      for (let q = 0; q < questionCount; q += 1) {\n        const countResult = readVarint(bytes, offset);\n        const count = countResult.value;\n        offset = countResult.offset;\n        const indices = [];\n        for (let k = 0; k < count; k += 1) {\n          const idxResult = readVarint(bytes, offset);\n          indices.push(idxResult.value);\n          offset = idxResult.offset;\n        }\n        answers.push(indices);\n      }\n\n      const cells = Array(headers.length).fill(\"\");\n      if (chooserIndex < names.length) {\n        cells[nameIndex] = names[chooserIndex];\n      }\n      let answerIndex = 0;\n      for (let i = 0; i < headers.length; i += 1) {\n        if (i === nameIndex) {\n          continue;\n        }\n        const indices = answers[answerIndex] || [];\n        const picks = indices.map((idx) => names[idx]).filter(Boolean);\n        cells[i] = picks.join(\", \");\n        answerIndex += 1;\n      }\n      lines.push(cells.map(escapeCsvCell).join(\",\"));\n    }\n\n    return lines.join(\"\\n\");\n  }\n\n  function writeVarint(value, bytes) {\n    let current = Math.max(0, Math.floor(value));\n    while (current >= 128) {\n      bytes.push((current % 128) + 128);\n      current = Math.floor(current / 128);\n    }\n    bytes.push(current);\n  }\n\n  function readVarint(bytes, offset) {\n    let value = 0;\n    let shift = 0;\n    let index = offset;\n    while (index < bytes.length) {\n      const byte = bytes[index];\n      index += 1;\n      value += (byte & 0x7f) * (2 ** shift);\n      if ((byte & 0x80) === 0) {\n        return { value, offset: index };\n      }\n      shift += 7;\n    }\n    throw new Error(\"Link dati non valido.\");\n  }\n\n  function writeString(text, bytes) {\n    const encoded = new TextEncoder().encode(text);\n    writeVarint(encoded.length, bytes);\n    encoded.forEach((byte) => bytes.push(byte));\n  }\n\n  function readString(bytes, offset) {\n    const lengthResult = readVarint(bytes, offset);\n    const length = lengthResult.value;\n    const start = lengthResult.offset;\n    const end = start + length;\n    if (end > bytes.length) {\n      throw new Error(\"Link dati non valido.\");\n    }\n    const chunk = bytes.slice(start, end);\n    return { value: new TextDecoder().decode(chunk), offset: end };\n  }\n\n  function readListOfStrings(bytes, offset) {\n    const countResult = readVarint(bytes, offset);\n    const count = countResult.value;\n    let currentOffset = countResult.offset;\n    const values = [];\n    for (let i = 0; i < count; i += 1) {\n      const item = readString(bytes, currentOffset);\n      values.push(item.value);\n      currentOffset = item.offset;\n    }\n    return { value: values, offset: currentOffset };\n  }\n\n  async function encodeLinkPayload(payload) {\n    if (payload instanceof Uint8Array) {\n      if (typeof CompressionStream === \"function\") {\n        const compressed = await gzipCompressBytes(payload);\n        return `gzb.${base64UrlEncodeBytes(compressed)}`;\n      }\n      return `bin.${base64UrlEncodeBytes(payload)}`;\n    }\n    if (typeof CompressionStream === \"function\") {\n      const compressed = await gzipCompress(payload);\n      return `gz.${base64UrlEncodeBytes(compressed)}`;\n    }\n    return `raw.${base64UrlEncode(payload)}`;\n  }\n\n  async function decodeLinkPayload(encoded) {\n    if (encoded.startsWith(\"gzb.\")) {\n      const bytes = base64UrlDecodeBytes(encoded.slice(4));\n      if (!bytes) {\n        setStatus(\"Link dati non valido.\", true);\n        return null;\n      }\n      const decompressed = await gzipDecompressBytes(bytes);\n      if (!decompressed) {\n        return null;\n      }\n      return { kind: \"bytes\", value: decompressed };\n    }\n    if (encoded.startsWith(\"bin.\")) {\n      const bytes = base64UrlDecodeBytes(encoded.slice(4));\n      if (!bytes) {\n        setStatus(\"Link dati non valido.\", true);\n        return null;\n      }\n      return { kind: \"bytes\", value: bytes };\n    }\n    if (encoded.startsWith(\"gz.\")) {\n      const bytes = base64UrlDecodeBytes(encoded.slice(3));\n      if (!bytes) {\n        setStatus(\"Link dati non valido.\", true);\n        return null;\n      }\n      const text = await gzipDecompress(bytes);\n      return text ? { kind: \"text\", value: text } : null;\n    }\n    if (encoded.startsWith(\"raw.\")) {\n      return { kind: \"text\", value: base64UrlDecode(encoded.slice(4)) };\n    }\n    const bytes = base64UrlDecodeBytes(encoded);\n    if (bytes) {\n      const text = await gzipDecompress(bytes, true);\n      if (text) {\n        return { kind: \"text\", value: text };\n      }\n    }\n    const fallback = base64UrlDecode(encoded);\n    return fallback ? { kind: \"text\", value: fallback } : null;\n  }\n\n  async function gzipCompressBytes(bytes) {\n    const stream = new CompressionStream(\"gzip\");\n    const writer = stream.writable.getWriter();\n    writer.write(bytes);\n    writer.close();\n    const buffer = await new Response(stream.readable).arrayBuffer();\n    return new Uint8Array(buffer);\n  }\n\n  async function gzipDecompressBytes(bytes, silentFailure) {\n    if (typeof DecompressionStream !== \"function\") {\n      if (!silentFailure) {\n        setStatus(\"Il browser non supporta la decompressione dei link.\", true);\n      }\n      return null;\n    }\n    try {\n      const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream(\"gzip\"));\n      const buffer = await new Response(stream).arrayBuffer();\n      return new Uint8Array(buffer);\n    } catch (error) {\n      if (!silentFailure) {\n        setStatus(\"Link dati non valido.\", true);\n      }\n      return null;\n    }\n  }\n\n  async function gzipCompress(text) {\n    const encoder = new TextEncoder();\n    return gzipCompressBytes(encoder.encode(text));\n  }\n\n  async function gzipDecompress(bytes, silentFailure) {\n    const decompressed = await gzipDecompressBytes(bytes, silentFailure);\n    if (!decompressed) {\n      return null;\n    }\n    return new TextDecoder().decode(decompressed);\n  }\n\n  async function initializeFromStorage() {\n    const restored = await restoreFromLink();\n    if (restored) {\n      return;\n    }\n    if (restoreDatasets()) {\n      return;\n    }\n  }\n\n  function minMaxArray(values) {\n    if (!values.length) {\n      return { min: 0, max: 0 };\n    }\n    let min = Number.POSITIVE_INFINITY;\n    let max = Number.NEGATIVE_INFINITY;\n    values.forEach((value) => {\n      min = Math.min(min, value);\n      max = Math.max(max, value);\n    });\n    if (!Number.isFinite(min) || !Number.isFinite(max)) {\n      return { min: 0, max: 0 };\n    }\n    return { min, max };\n  }\n\n  function flattenMatrix(matrix) {\n    return matrix.reduce((acc, row) => acc.concat(row), []);\n  }\n\n  function getMinMaxConfig(matrix, rowTotals, colTotals, colorConfig) {\n    const matrixValues = flattenMatrix(matrix);\n    const totalsValues = []\n      .concat(rowTotals || [])\n      .concat(colTotals || []);\n    const combinedValues = matrixValues.concat(totalsValues);\n\n    const matrixRange = minMaxArray(matrixValues);\n    const totalsRange = minMaxArray(totalsValues);\n    const combinedRange = minMaxArray(combinedValues);\n\n    const pickRange = (scope) => {\n      if (scope === \"combined\") {\n        return combinedRange;\n      }\n      if (scope === \"totals\") {\n        return totalsRange;\n      }\n      return matrixRange;\n    };\n\n    return {\n      matrix: pickRange(colorConfig?.matrix?.scope || \"matrix\"),\n      totals: pickRange(colorConfig?.totals?.scope || \"totals\")\n    };\n  }\n\n  function applyHeatmap(cell, value, min, max, palette) {\n    if (!palette) {\n      return;\n    }\n    const t = min === max ? 0 : (value - min) / (max - min);\n    const color = palette.length === 2 ? interpolateBi(palette, t) : interpolateTri(palette, t);\n    cell.style.backgroundColor = color;\n    cell.style.color = textColorFor(color);\n  }\n\n  function applySummaryColors(table, analysis) {\n    const dataRows = Array.from(table.querySelectorAll(\"tbody tr\"));\n    const values = analysis.summaryRows;\n    if (!dataRows.length) {\n      return;\n    }\n\n    const columns = [\n      { index: 1, palette: PALETTE.posMatrix },\n      { index: 2, palette: PALETTE.posMatrix },\n      { index: 3, palette: PALETTE.posMatrix },\n      { index: 4, palette: PALETTE.posMatrix },\n      { index: 5, palette: PALETTE.negMatrix },\n      { index: 6, palette: PALETTE.negMatrix },\n      { index: 7, palette: PALETTE.negMatrix },\n      { index: 8, palette: PALETTE.negMatrix },\n      { index: 9, palette: PALETTE.posMatrix },\n      { index: 10, palette: PALETTE.negMatrix },\n      { index: 11, palette: PALETTE.posMatrix },\n      { index: 12, palette: PALETTE.negMatrix },\n      { index: 13, palette: PALETTE.posMatrix },\n      { index: 14, palette: PALETTE.negMatrix },\n      { index: 15, palette: PALETTE.nonRic },\n      { index: 16, palette: PALETTE.nonRic }\n    ];\n\n    const columnValues = new Map();\n    columns.forEach(({ index }) => {\n      columnValues.set(index, values.map((row) => getSummaryValue(row, index)));\n    });\n\n    const columnRanges = new Map();\n    columnValues.forEach((vals, index) => {\n      columnRanges.set(index, minMaxArray(vals));\n    });\n\n    dataRows.forEach((row, rowIndex) => {\n      const cells = row.querySelectorAll(\"th, td\");\n      columns.forEach(({ index, palette }) => {\n        const cell = cells[index];\n        if (!cell) {\n          return;\n        }\n        const value = getSummaryValue(values[rowIndex], index);\n        const range = columnRanges.get(index);\n        applyHeatmap(cell, value, range.min, range.max, palette);\n      });\n    });\n  }\n\n  function getSummaryValue(row, index) {\n    switch (index) {\n      case 1:\n        return row.positiveReceived.Tecniche;\n      case 2:\n        return row.positiveReceived.Attitudinali;\n      case 3:\n        return row.positiveReceived.Sociali;\n      case 4:\n        return row.positiveReceived.Totali;\n      case 5:\n        return row.negativeReceived.Tecniche;\n      case 6:\n        return row.negativeReceived.Attitudinali;\n      case 7:\n        return row.negativeReceived.Sociali;\n      case 8:\n        return row.negativeReceived.Totali;\n      case 9:\n        return row.positiveGiven;\n      case 10:\n        return row.negativeGiven;\n      case 11:\n        return row.reciprociPos;\n      case 12:\n        return row.reciprociNeg;\n      case 13:\n        return row.forzaLegami;\n      case 14:\n        return row.forzaAntagonismo;\n      case 15:\n        return row.nonRicambiateDate;\n      case 16:\n        return row.nonRicambiateRicevute;\n      default:\n        return 0;\n    }\n  }\n\n  function applyLabelFill(cell, value, mode) {\n    const normalized = value.toLowerCase();\n    if (mode === \"positive\") {\n      if (normalized === \"alta\") {\n        setCellFill(cell, \"#ccffcc\");\n      } else if (normalized === \"media\") {\n        setCellFill(cell, \"#ffffcc\");\n      } else if (normalized === \"bassa\") {\n        setCellFill(cell, \"#ffcccc\");\n      }\n      return;\n    }\n\n    if (normalized === \"alta\") {\n      setCellFill(cell, \"#ffcccc\");\n    } else if (normalized === \"media\") {\n      setCellFill(cell, \"#ffffcc\");\n    } else if (normalized === \"bassa\") {\n      setCellFill(cell, \"#ccffcc\");\n    }\n  }\n\n  function applyEquilibrioFill(cell, value) {\n    const normalized = value.toLowerCase();\n    if (normalized === \"selettiva\") {\n      setCellFill(cell, \"#ffffcc\");\n    } else if (normalized === \"bilanciata\") {\n      setCellFill(cell, \"#ccffcc\");\n    } else if (normalized === \"ignorata\") {\n      setCellFill(cell, \"#ffcccc\");\n    }\n  }\n\n  function applyEtichettaFill(cell, value) {\n    const normalized = value.toLowerCase();\n    const positiveHints = [\"leader positiva\", \"leader silenziosa\", \"leader\", \"stimata\", \"benvoluta\", \"apprezzata\", \"figura di riferimento\"];\n    const neutralHints = [\"neutrale\", \"bilanciata\", \"presenza discreta\"];\n    const negativeHints = [\"controversa\", \"esclusa\", \"invisibile\", \"marginale\", \"trascurata\", \"non considerata\", \"dispersa\"];\n\n    if (positiveHints.some((hint) => normalized.includes(hint))) {\n      setCellFill(cell, \"#ccffcc\");\n      return;\n    }\n    if (negativeHints.some((hint) => normalized.includes(hint))) {\n      setCellFill(cell, \"#ffcccc\");\n      return;\n    }\n    if (neutralHints.some((hint) => normalized.includes(hint))) {\n      setCellFill(cell, \"#ffffcc\");\n    }\n  }\n\n  function setCellFill(cell, color) {\n    cell.style.backgroundColor = color;\n    cell.style.color = \"#1c201a\";\n  }\n\n  function interpolateBi(colors, t) {\n    const [a, b] = colors;\n    return mixHex(a, b, t);\n  }\n\n  function interpolateTri(colors, t) {\n    const [a, b, c] = colors;\n    if (t <= 0.5) {\n      return mixHex(a, b, t / 0.5);\n    }\n    return mixHex(b, c, (t - 0.5) / 0.5);\n  }\n\n  function mixHex(a, b, t) {\n    const ca = hexToRgb(a);\n    const cb = hexToRgb(b);\n    const r = Math.round(ca.r + (cb.r - ca.r) * t);\n    const g = Math.round(ca.g + (cb.g - ca.g) * t);\n    const bVal = Math.round(ca.b + (cb.b - ca.b) * t);\n    return `rgb(${r}, ${g}, ${bVal})`;\n  }\n\n  function hexToRgb(hex) {\n    const clean = hex.replace(\"#\", \"\");\n    const num = parseInt(clean, 16);\n    return {\n      r: (num >> 16) & 255,\n      g: (num >> 8) & 255,\n      b: num & 255\n    };\n  }\n\n  function textColorFor(rgb) {\n    const match = rgb.match(/rgb\\\\((\\\\d+),\\\\s*(\\\\d+),\\\\s*(\\\\d+)\\\\)/);\n    if (!match) {\n      return \"#1c201a\";\n    }\n    const r = Number(match[1]);\n    const g = Number(match[2]);\n    const b = Number(match[3]);\n    const luminance = (0.299 * r + 0.587 * g + 0.114 * b) / 255;\n    return luminance > 0.65 ? \"#1c201a\" : \"#fdfcf8\";\n  }\n\n  function extractCode(value) {\n    const trimmed = value.trim();\n    const match = trimmed.match(/#(?:[^=]*=)?(.+)$/);\n    if (match) {\n      return match[1];\n    }\n    if (trimmed.includes(`${LINK_PARAM}=`)) {\n      const parts = trimmed.split(`${LINK_PARAM}=`);\n      return parts[parts.length - 1].trim();\n    }\n    return trimmed;\n  }\n})();\n";


  if ("serviceWorker" in navigator && !window.TEAMWEAVE_DISABLE_SW) {
    window.addEventListener("load", () => {
      navigator.serviceWorker.register("sw.js").then((registration) => {
        registration.update().catch(() => undefined);
        registration.addEventListener("updatefound", () => {
          const newWorker = registration.installing;
          if (!newWorker) {
            return;
          }
          newWorker.addEventListener("statechange", () => {
            if (newWorker.state === "installed" && navigator.serviceWorker.controller) {
              newWorker.postMessage({ type: "SKIP_WAITING" });
            }
          });
        });
      }).catch(() => undefined);

      navigator.serviceWorker.addEventListener("controllerchange", () => {
        window.location.reload();
      });
    });
  }

  fileInput.addEventListener("change", (event) => {
    const files = Array.from(event.target.files || []);
    if (!files.length) {
      return;
    }
    readFiles(files);
    event.target.value = "";
  });

  datasetSelect.addEventListener("change", () => {
    setCurrentDataset(datasetSelect.value);
  });

  compareSelectA.addEventListener("change", () => {
    ensureCompareSelection();
    const active = getActiveView() || "responses";
    renderView(active);
    saveDatasetState();
    updateDatasetManager();
  });

  compareSelectB.addEventListener("change", () => {
    ensureCompareSelection();
    const active = getActiveView() || "responses";
    renderView(active);
    saveDatasetState();
    updateDatasetManager();
  });

  importCodeBtn.addEventListener("click", async () => {
    const value = importCodeInput.value;
    if (!value || !value.trim()) {
      setStatus("Incolla un codice prima di importare.", true);
      return;
    }
    const decoded = await decodeLinkPayload(extractCode(value));
    let csv = null;
    if (decoded && decoded.kind === "bytes") {
      csv = unpackCsvFromBinary(decoded.value);
    } else if (decoded && decoded.kind === "text") {
      csv = decodePackedCsv(decoded.value);
    }
    if (!csv) {
      setStatus("Codice non valido.", true);
      return;
    }
    loadCsv(csv, { name: `Codice ${datasetCounter}`, persist: true });
    datasetCounter += 1;
  });

  exportLinkBtn.addEventListener("click", async () => {
    const dataset = getCurrentDataset();
    if (!dataset) {
      setStatus("Carica un CSV prima di creare il codice.", true);
      return;
    }
    let payload = dataset.csv;
    try {
      payload = packCsvForLink(dataset.csv);
    } catch (error) {
      payload = dataset.csv;
    }
    const encoded = await encodeLinkPayload(payload);
    exportLinkInput.value = encoded;
    exportBox.classList.remove("hidden");
  });

  copyLinkBtn.addEventListener("click", async () => {
    const value = exportLinkInput.value;
    if (!value) {
      return;
    }
    try {
      await navigator.clipboard.writeText(value);
      setStatus("Codice copiato negli appunti.", false);
    } catch (error) {
      setStatus("Impossibile copiare il codice.", true);
    }
  });

  exportCsvBtn.addEventListener("click", () => {
    const dataset = getCurrentDataset();
    if (!dataset) {
      setStatus("Nessun CSV salvato in memoria.", true);
      return;
    }
    downloadCsv(dataset.csv);
  });

  exportHtmlBtn.addEventListener("click", async () => {
    const dataset = getCurrentDataset();
    if (!dataset) {
      setStatus("Carica un CSV prima di esportare l'HTML.", true);
      return;
    }
    try {
      const html = await buildStaticHtml(dataset);
      downloadHtml(html, dataset.name);
    } catch (error) {
      setStatus("Impossibile esportare l'HTML.", true);
    }
  });


  tabs.forEach((tab) => {
    tab.addEventListener("click", () => {
      if (!currentAnalysis) {
        return;
      }
      tabs.forEach((btn) => btn.classList.remove("active"));
      tab.classList.add("active");
      const view = tab.dataset.view;
      saveView(view);
      renderView(view);
    });
  });

  mainTabs.forEach((tab) => {
    tab.addEventListener("click", () => {
      mainTabs.forEach((btn) => btn.classList.remove("active"));
      tab.classList.add("active");
      const target = tab.dataset.main;
      const isGenerator = target === "generator";
      if (analysisSection) {
        analysisSection.classList.toggle("hidden", isGenerator);
      }
      if (generatorSection) {
        generatorSection.classList.toggle("hidden", !isGenerator);
      }
    });
  });

  initTeamweaveFormGenerator();
  initializeFromStorage();

  function readFile(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result);
      reader.onerror = () => reject(new Error("Impossibile leggere il file."));
      reader.readAsText(file);
    });
  }

  async function readFiles(files) {
    for (const file of files) {
      try {
        const content = await readFile(file);
        loadCsv(content, { name: file.name, persist: true });
      } catch (error) {
        setStatus("Impossibile leggere il file.", true);
      }
    }
  }

  function loadCsv(text, options = {}) {
    const { name = `Dataset ${datasets.length + 1}`, persist = true, replaceAll = false } = options;
    try {
      const dataset = createDatasetFromCsv(text, name);
      if (replaceAll) {
        datasets.length = 0;
        visibleDatasetIds.clear();
        hasVisibleState = false;
      }
      datasets.push(dataset);
      visibleDatasetIds.add(dataset.id);
      datasetCounter = Math.max(datasetCounter, datasets.length + 1);
      saveDatasets();
      setCurrentDataset(dataset.id, { persist, includeInComparison: true });
    } catch (error) {
      setStatus(error.message, true);
    }
  }

  function createDatasetFromCsv(text, name) {
    const sanitized = text.replace(/^\uFEFF/, "");
    const { headers, rows } = parseCsv(sanitized);
    const analysis = analyzeData(headers, rows);
    return {
      id: `ds-${Date.now()}-${Math.random().toString(16).slice(2, 8)}`,
      name,
      csv: sanitized,
      analysis
    };
  }

  function setStatus(message, isError) {
    statusEl.textContent = message;
    statusEl.classList.toggle("error", isError);
  }

  function saveView(view) {
    try {
      localStorage.setItem(VIEW_KEY, view);
    } catch (error) {
      return;
    }
  }

  function restoreView() {
    try {
      const cached = localStorage.getItem(VIEW_KEY);
      if (!cached) {
        return null;
      }
      const valid = tabs.some((tab) => tab.dataset.view === cached);
      return valid ? cached : null;
    } catch (error) {
      return null;
    }
  }

  function saveDatasets() {
    try {
      const payload = datasets
        .filter((dataset) => dataset.name !== "Ultimo CSV")
        .map((dataset) => ({
          id: dataset.id,
          name: dataset.name,
          csv: dataset.csv
        }));
      localStorage.setItem(DATASETS_KEY, JSON.stringify(payload));
    } catch (error) {
      setStatus("Memoria del browser piena: impossibile salvare i dataset.", true);
    }
  }

  function pruneLegacyDatasets() {
    let removed = false;
    for (let i = datasets.length - 1; i >= 0; i -= 1) {
      if (datasets[i].name === "Ultimo CSV") {
        datasets.splice(i, 1);
        removed = true;
      }
    }
    if (removed) {
      if (!datasets.some((dataset) => dataset.id === currentDatasetId)) {
        currentDatasetId = datasets[0]?.id || null;
      }
      saveDatasets();
    }
    return removed;
  }

  function saveDatasetState() {
    try {
      const state = {
        currentDatasetId,
        compareA: compareSelectA?.value || null,
        compareB: compareSelectB?.value || null,
        visibleIds: Array.from(visibleDatasetIds)
      };
      localStorage.setItem(DATASET_STATE_KEY, JSON.stringify(state));
    } catch (error) {
      return;
    }
  }

  function restoreDatasets() {
    try {
      const cached = localStorage.getItem(DATASETS_KEY);
      if (!cached) {
        return false;
      }
      const entries = JSON.parse(cached);
      if (!Array.isArray(entries) || entries.length === 0) {
        return false;
      }
      datasets.length = 0;
      let removedLegacy = false;
      entries.forEach((entry) => {
        if (!entry || !entry.csv) {
          return;
        }
        if (entry.name === "Ultimo CSV") {
          removedLegacy = true;
          return;
        }
        try {
          const dataset = createDatasetFromCsv(entry.csv, entry.name || `Dataset ${datasets.length + 1}`);
          dataset.id = entry.id || dataset.id;
          datasets.push(dataset);
        } catch (error) {
          return;
        }
      });
      pruneLegacyDatasets();
      if (removedLegacy) {
        saveDatasets();
      }
      if (!datasets.length) {
        return false;
      }
      isRestoringDatasets = true;
      datasetCounter = Math.max(datasetCounter, datasets.length + 1);
      updateDatasetControls();
      const stateRaw = localStorage.getItem(DATASET_STATE_KEY);
      let nextId = datasets[0].id;
      if (stateRaw) {
        try {
          const state = JSON.parse(stateRaw);
          if (Array.isArray(state?.visibleIds)) {
            hasVisibleState = true;
            visibleDatasetIds = new Set(state.visibleIds);
          }
          if (state?.currentDatasetId && datasets.some((d) => d.id === state.currentDatasetId)) {
            nextId = state.currentDatasetId;
          }
          if (state?.compareA) {
            compareSelectA.value = state.compareA;
          }
          if (state?.compareB) {
            compareSelectB.value = state.compareB;
          }
          ensureCompareSelection();
        } catch (error) {
          return false;
        }
      }
      setCurrentDataset(nextId, { persist: false });
      isRestoringDatasets = false;
      saveDatasetState();
      return true;
    } catch (error) {
      isRestoringDatasets = false;
      return false;
    }
  }

  async function restoreFromLink() {
    const hash = location.hash.replace(/^#/, "");
    if (!hash.startsWith(`${LINK_PARAM}=`)) {
      return false;
    }
    const encoded = hash.slice(LINK_PARAM.length + 1);
    const decoded = await decodeLinkPayload(encoded);
    let csv = null;
    if (decoded && decoded.kind === "bytes") {
      csv = unpackCsvFromBinary(decoded.value);
    } else if (decoded && decoded.kind === "text") {
      csv = decodePackedCsv(decoded.value);
    }
    if (csv) {
      loadCsv(csv, { name: "Link dati", persist: true, replaceAll: true });
      return true;
    }
    return false;
  }

  function parseCsv(text) {
    const rows = [];
    let current = [];
    let value = "";
    let inQuotes = false;

    for (let i = 0; i < text.length; i += 1) {
      const char = text[i];
      const next = text[i + 1];
      if (char === '"') {
        if (inQuotes && next === '"') {
          value += '"';
          i += 1;
        } else {
          inQuotes = !inQuotes;
        }
      } else if (char === "," && !inQuotes) {
        current.push(value);
        value = "";
      } else if ((char === "\n" || char === "\r") && !inQuotes) {
        if (char === "\r" && next === "\n") {
          i += 1;
        }
        current.push(value);
        value = "";
        if (current.some((cell) => cell.trim() !== "")) {
          rows.push(current);
        }
        current = [];
      } else {
        value += char;
      }
    }
    if (value.length || current.length) {
      current.push(value);
      if (current.some((cell) => cell.trim() !== "")) {
        rows.push(current);
      }
    }

    if (rows.length < 2) {
      throw new Error("CSV non valido o vuoto.");
    }

    const headers = rows[0].map((cell) => cell.trim());
    const dataRows = rows.slice(1);

    return { headers, rows: dataRows };
  }

  function analyzeData(headers, rows) {
    const nameIndex = findNameColumn(headers);
    const firstQuestionIndex = nameIndex + 1;
    if (firstQuestionIndex >= headers.length) {
      throw new Error("CSV senza colonne di domande riconoscibili.");
    }

    const questionHeaders = headers.slice(firstQuestionIndex);
    const questionMeta = questionHeaders.map((question, idx) => {
      const tagged = extractCategoryTag(question);
      const normalized = normalizeQuestion(tagged.question);
      const category = tagged.category || CATEGORY_MAP_NORMALIZED.get(normalized) || null;
      return {
        question: tagged.question,
        category,
        positive: idx % 2 === 0
      };
    });
    const posQuestionLabels = [];
    const negQuestionLabels = [];
    const posIndexByMeta = [];
    const negIndexByMeta = [];
    questionMeta.forEach((meta, idx) => {
      if (meta.positive) {
        posIndexByMeta[idx] = posQuestionLabels.length;
        posQuestionLabels.push(meta.question);
        return;
      }
      negIndexByMeta[idx] = negQuestionLabels.length;
      negQuestionLabels.push(meta.question);
    });

    const names = [];
    const nameIndexMap = new Map();
    const normalizedMap = new Map();
    const rowsNormalized = rows.map((row) => row.map((cell) => cell.trim()));

    rowsNormalized.forEach((row) => {
      const rawName = row[nameIndex] || "";
      const normalized = normalizeName(rawName);
      if (!normalized) {
        return;
      }
      if (!nameIndexMap.has(normalized)) {
        nameIndexMap.set(normalized, names.length);
        normalizedMap.set(normalized, rawName.trim());
        names.push(rawName.trim());
      }
    });

    if (names.length === 0) {
      throw new Error("Nessun nome trovato nella colonna 'Seleziona il tuo nome'.");
    }

    const size = names.length;
    const posMatrix = createMatrix(size, 0);
    const negMatrix = createMatrix(size, 0);
    const positiveByCategory = Object.fromEntries(CATEGORIES.map(category => [category, createMatrix(size, 0)]));
    const leadershipPos = createMatrix(size, 0);
    const leadershipNeg = createMatrix(size, 0);
    const receivedPosByCat = initCategoryMap(names, CATEGORIES);
    const receivedNegByCat = initCategoryMap(names, CATEGORIES);
    const posReceivedByQuestion = createRectMatrix(size, posQuestionLabels.length, 0);
    const negReceivedByQuestion = createRectMatrix(size, negQuestionLabels.length, 0);
    const unknownSelections = new Set();
    const missingCategories = new Set();

    rowsNormalized.forEach((row) => {
      const chooserRaw = row[nameIndex] || "";
      const chooserKey = normalizeName(chooserRaw);
      if (!chooserKey || !nameIndexMap.has(chooserKey)) {
        return;
      }
      const chooserIndex = nameIndexMap.get(chooserKey);

      questionMeta.forEach((meta, idx) => {
        const cell = row[firstQuestionIndex + idx] || "";
        const picks = splitNames(cell);
        const seen = new Set();
        if (!meta.category) {
          if (cell.trim() !== "") {
            missingCategories.add(meta.question);
          }
          return;
        }

        picks.forEach((pick) => {
          const pickKey = normalizeName(pick);
          if (!pickKey || seen.has(pickKey)) {
            return;
          }
          seen.add(pickKey);
          if (!nameIndexMap.has(pickKey)) {
            unknownSelections.add(pick.trim());
            return;
          }
          const pickIndex = nameIndexMap.get(pickKey);

          if (meta.positive) {
            if (chooserIndex !== pickIndex) {
              posMatrix[chooserIndex][pickIndex] += 1;
              positiveByCategory[meta.category][chooserIndex][pickIndex] += 1;
              if (meta.category === "Attitudinali" || meta.category === "Sociali") {
                leadershipPos[chooserIndex][pickIndex] += 1;
              }
            }
            receivedPosByCat.get(pickKey)[meta.category] += 1;
            const qIndex = posIndexByMeta[idx];
            if (qIndex != null) {
              posReceivedByQuestion[pickIndex][qIndex] += 1;
            }
          } else {
            if (chooserIndex !== pickIndex) {
              negMatrix[chooserIndex][pickIndex] += 1;
              if (meta.category === "Attitudinali" || meta.category === "Sociali") {
                leadershipNeg[chooserIndex][pickIndex] += 1;
              }
            }
            receivedNegByCat.get(pickKey)[meta.category] += 1;
            const qIndex = negIndexByMeta[idx];
            if (qIndex != null) {
              negReceivedByQuestion[pickIndex][qIndex] += 1;
            }
          }
        });
      });
    });

    const posRowSum = sumRows(posMatrix);
    const posColSum = sumColumns(posMatrix);
    const negRowSum = sumRows(negMatrix);
    const negColSum = sumColumns(negMatrix);

    const reciprociPos = buildReciprociMatrix(posMatrix);
    const reciprociNeg = buildReciprociMatrix(negMatrix);

    const forzaLegami = buildForzaMatrix(posMatrix);
    const forzaAntagonismo = buildForzaMatrix(negMatrix);

    const nonRicambiatePos = buildNonRicambiateMatrix(posMatrix, reciprociPos);

    const reciprociPosRowSum = sumRows(reciprociPos);
    const reciprociNegRowSum = sumRows(reciprociNeg);

    const forzaLegamiRowSum = sumRows(forzaLegami);
    const forzaAntagonismoRowSum = sumRows(forzaAntagonismo);
    const nonRicambiateRowSum = sumRows(nonRicambiatePos);
    const nonRicambiateColSum = sumColumns(nonRicambiatePos);

    const summaryRows = names.map((name, index) => {
      const key = normalizeName(name);
      const posCats = receivedPosByCat.get(key);
      const negCats = receivedNegByCat.get(key);
      return {
        name,
        positiveReceived: {
          Tecniche: posCats.Tecniche,
          Attitudinali: posCats.Attitudinali,
          Sociali: posCats.Sociali,
          Totali: posColSum[index]
        },
        negativeReceived: {
          Tecniche: negCats.Tecniche,
          Attitudinali: negCats.Attitudinali,
          Sociali: negCats.Sociali,
          Totali: negColSum[index]
        },
        positiveGiven: posRowSum[index],
        negativeGiven: reciprociNegRowSum[index],
        reciprociPos: reciprociPosRowSum[index],
        reciprociNeg: reciprociNegRowSum[index],
        forzaLegami: forzaLegamiRowSum[index],
        forzaAntagonismo: forzaAntagonismoRowSum[index],
        nonRicambiateDate: nonRicambiateRowSum[index],
        nonRicambiateRicevute: nonRicambiateColSum[index]
      };
    });

    const averages = computeAverages(summaryRows);
    const classifications = summaryRows.map((row) => {
      const inflPos = classifyInfluence(row.positiveReceived.Totali, averages.positiveReceivedTotal);
      const inflNeg = classifyInfluence(row.negativeReceived.Totali, averages.negativeReceivedTotal);
      const byCategory = Object.fromEntries(CATEGORIES.map((category) => {
        const positiveAverage = averages[`positiveReceived${category}`];
        const negativeAverage = averages[`negativeReceived${category}`];
        const positive = positiveAverage > 0
          ? classifyInfluence(row.positiveReceived[category], positiveAverage) : "Assente";
        const negative = negativeAverage > 0
          ? classifyInfluence(row.negativeReceived[category], negativeAverage) : "Assente";
        return [category, {
          inflPos: positive,
          inflNeg: negative,
          label: synthesizeCategoryLabel(category, positive, negative)
        }];
      }));
      const equilibrio = classifyBalance(
        row.nonRicambiateDate,
        row.nonRicambiateRicevute,
        averages.nonRicambiateDate,
        averages.nonRicambiateRicevute
      );
      return {
        name: row.name,
        inflPos,
        inflNeg,
        equilibrio,
        byCategory,
        label: CATEGORIES.map((category) => byCategory[category].label).join(" · ")
      };
    });

    return {
      headers,
      rows: rowsNormalized,
      names,
      matrices: {
        posMatrix,
        positiveByCategory,
        negMatrix,
        leadershipPos,
        leadershipNeg,
        reciprociPos,
        reciprociNeg,
        forzaLegami,
        forzaAntagonismo,
        nonRicambiatePos
      },
      totals: {
        posRowSum,
        posColSum,
        negRowSum,
        negColSum,
        reciprociPosRowSum,
        reciprociNegRowSum,
        forzaLegamiRowSum,
        forzaAntagonismoRowSum,
        nonRicambiateRowSum,
        nonRicambiateColSum
      },
      questionMeta,
      summaryRows,
      averages,
      classifications,
      questionStats: {
        posLabels: posQuestionLabels,
        negLabels: negQuestionLabels,
        posReceivedByQuestion,
        negReceivedByQuestion
      },
      warnings: {
        unknownSelections: Array.from(unknownSelections).sort(),
        missingCategories: Array.from(missingCategories).sort()
      }
    };
  }

  function findNameColumn(headers) {
    const idx = headers.findIndex((header) =>
      header.toLowerCase().includes("seleziona il tuo nome")
    );
    if (idx !== -1) {
      return idx;
    }
    return 1;
  }

  function normalizeName(name) {
    return name.trim().replace(/\s+/g, " ").toLowerCase();
  }

  function extractCategoryTag(question) {
    const raw = String(question || "");
    const match = raw.match(/^\s*\[(Tecniche|Attitudinali|Sociali)\]\s*/i);
    if (!match) {
      return { question: raw, category: null };
    }
    const cleaned = raw.slice(match[0].length).trim();
    const lowered = match[1].toLowerCase();
    const category = lowered.startsWith("tec")
      ? "Tecniche"
      : lowered.startsWith("att")
        ? "Attitudinali"
        : "Sociali";
    return { question: cleaned || raw, category };
  }

  function normalizeQuestion(question) {
    return question
      .trim()
      .replace(/[’‘]/g, "'")
      .replace(/\s+/g, " ")
      .toLowerCase();
  }

  function escapeQuotes(text) {
    return String(text || "")
      .replace(/\\/g, "\\\\")
      .replace(/"/g, '\\"')
      .replace(/\r?\n/g, "\\n");
  }

  function splitNames(value) {
    if (!value) {
      return [];
    }
    return value
      .split(",")
      .map((part) => part.trim())
      .filter(Boolean);
  }

  function createMatrix(size, fillValue) {
    return Array.from({ length: size }, () => Array(size).fill(fillValue));
  }

  function createRectMatrix(rows, cols, fillValue) {
    return Array.from({ length: rows }, () => Array(cols).fill(fillValue));
  }

  function initCategoryMap(names, categories) {
    const map = new Map();
    names.forEach((name) => {
      const entry = {};
      categories.forEach((cat) => {
        entry[cat] = 0;
      });
      map.set(normalizeName(name), entry);
    });
    return map;
  }

  function sumRows(matrix) {
    return matrix.map((row) => row.reduce((acc, value) => acc + value, 0));
  }

  function sumColumns(matrix) {
    const size = matrix.length;
    const sums = Array(size).fill(0);
    matrix.forEach((row) => {
      row.forEach((value, index) => {
        sums[index] += value;
      });
    });
    return sums;
  }

  function buildReciprociMatrix(matrix) {
    const size = matrix.length;
    const result = createMatrix(size, 0);
    for (let i = 0; i < size; i += 1) {
      for (let j = 0; j < size; j += 1) {
        if (i === j) {
          result[i][j] = 0;
        } else if (matrix[i][j] > 0 && matrix[j][i] > 0) {
          result[i][j] = 1;
        }
      }
    }
    return result;
  }

  function buildForzaMatrix(matrix) {
    const size = matrix.length;
    const result = createMatrix(size, 0);
    for (let i = 0; i < size; i += 1) {
      for (let j = 0; j < size; j += 1) {
        if (i === j) {
          result[i][j] = 0;
        } else {
          result[i][j] = Math.min(matrix[i][j], matrix[j][i]);
        }
      }
    }
    return result;
  }

  function buildNonRicambiateMatrix(matrix, reciproci) {
    const size = matrix.length;
    const result = createMatrix(size, 0);
    for (let i = 0; i < size; i += 1) {
      for (let j = 0; j < size; j += 1) {
        if (matrix[i][j] > 0 && reciproci[i][j] === 0) {
          result[i][j] = matrix[i][j];
        }
      }
    }
    return result;
  }

  function computeAverages(rows) {
    const count = rows.length || 1;
    const totals = {
      positiveReceivedTecniche: 0,
      positiveReceivedAttitudinali: 0,
      positiveReceivedSociali: 0,
      positiveReceivedTotal: 0,
      negativeReceivedTecniche: 0,
      negativeReceivedAttitudinali: 0,
      negativeReceivedSociali: 0,
      negativeReceivedTotal: 0,
      positiveGiven: 0,
      negativeGiven: 0,
      reciprociPos: 0,
      reciprociNeg: 0,
      forzaLegami: 0,
      forzaAntagonismo: 0,
      nonRicambiateDate: 0,
      nonRicambiateRicevute: 0
    };

    rows.forEach((row) => {
      totals.positiveReceivedTecniche += row.positiveReceived.Tecniche;
      totals.positiveReceivedAttitudinali += row.positiveReceived.Attitudinali;
      totals.positiveReceivedSociali += row.positiveReceived.Sociali;
      totals.positiveReceivedTotal += row.positiveReceived.Totali;
      totals.negativeReceivedTecniche += row.negativeReceived.Tecniche;
      totals.negativeReceivedAttitudinali += row.negativeReceived.Attitudinali;
      totals.negativeReceivedSociali += row.negativeReceived.Sociali;
      totals.negativeReceivedTotal += row.negativeReceived.Totali;
      totals.positiveGiven += row.positiveGiven;
      totals.negativeGiven += row.negativeGiven;
      totals.reciprociPos += row.reciprociPos;
      totals.reciprociNeg += row.reciprociNeg;
      totals.forzaLegami += row.forzaLegami;
      totals.forzaAntagonismo += row.forzaAntagonismo;
      totals.nonRicambiateDate += row.nonRicambiateDate;
      totals.nonRicambiateRicevute += row.nonRicambiateRicevute;
    });

    const averages = {};
    Object.keys(totals).forEach((key) => {
      averages[key] = totals[key] / count;
    });
    return averages;
  }

  function classifyInfluence(value, average) {
    if (!Number.isFinite(value)) {
      return "";
    }
    if (value >= average) {
      return "Alta";
    }
    if (value >= average / 2) {
      return "Media";
    }
    return "Bassa";
  }

  function synthesizeCategoryLabel(category, positive, negative) {
    const labels = {
      Tecniche: ["Leader tecnica", "Leader tecnica controversa", "Poco apprezzata tecnicamente", "Apprezzata tecnicamente", "Valutazione tecnica mista", "Poco considerata tecnicamente"],
      Sociali: ["Benvoluta nel gruppo", "Rapporti contrastanti", "Poco accolta nel gruppo", "Benvoluta nel gruppo", "Rapporti contrastanti", "Poco coinvolta socialmente"],
      Attitudinali: ["Impegno riconosciuto", "Impegno discusso", "Scarso impegno percepito", "Impegno apprezzato", "Impegno percepito in modo misto", "Impegno poco riconosciuto"]
    };
    if (positive === "Assente" && negative === "Assente") {
      return `${category}: nessuna scelta`;
    }
    const options = labels[category];
    if (positive === "Alta") {
      return negative === "Alta" ? options[1] : options[0];
    }
    if (negative === "Alta") return options[2];
    if (positive === "Media") {
      return negative === "Media" ? options[4] : options[3];
    }
    return negative === "Media" ? options[4] : options[5];
  }

  function classifyBalance(nonRicDate, nonRicRecv, avgDate, avgRecv) {
    if (!Number.isFinite(nonRicDate) || !Number.isFinite(nonRicRecv)) {
      return "";
    }
    if (nonRicRecv - nonRicDate >= avgDate) {
      return "Selettiva";
    }
    if (nonRicDate - nonRicRecv >= avgRecv) {
      return "Ignorata";
    }
    return "Bilanciata";
  }

  function synthesizeLabel(inflPos, inflNeg, equilibrio) {
    if (inflPos === "Alta") {
      if (inflNeg === "Alta") {
        if (equilibrio === "Selettiva") {
          return "Leader controversa";
        }
        if (equilibrio === "Bilanciata") {
          return "Figura di riferimento";
        }
        return "Figura controversa";
      }
      if (inflNeg === "Media") {
        if (equilibrio === "Selettiva") {
          return "Leader silenziosa";
        }
        if (equilibrio === "Bilanciata") {
          return "Benvoluta";
        }
        return "Stimata";
      }
      if (equilibrio === "Selettiva") {
        return "Leader positiva";
      }
      if (equilibrio === "Bilanciata") {
        return "Stimata";
      }
      return "Apprezzata";
    }

    if (inflPos === "Media") {
      if (inflNeg === "Alta") {
        if (equilibrio === "Ignorata") {
          return "Invisibile e controversa";
        }
        if (equilibrio === "Bilanciata") {
          return "Controversa";
        }
        return "Marginale";
      }
      if (inflNeg === "Media") {
        if (equilibrio === "Selettiva") {
          return "Bilanciata";
        }
        if (equilibrio === "Bilanciata") {
          return "Neutrale";
        }
        return "Presenza discreta";
      }
      if (equilibrio === "Selettiva") {
        return "Apprezzata";
      }
      if (equilibrio === "Bilanciata") {
        return "Stimata";
      }
      return "Presenza discreta";
    }

    if (inflNeg === "Alta") {
      if (equilibrio === "Ignorata") {
        return "Esclusa";
      }
      if (equilibrio === "Bilanciata") {
        return "Altruista";
      }
      return "Dispersa";
    }
    if (inflNeg === "Media") {
      if (equilibrio === "Ignorata") {
        return "Trascurata";
      }
      return "Non considerata";
    }
    return "Invisibile";
  }

  // Binary directed ties: repeated nominations across questions count once.
  // Density of mutual dyads and arc reciprocity have different denominators.
  // Gest et al. (2011), doi:10.1007/s11121-011-0229-2.
  function computeRelationMetrics(matrix) {
    const n = matrix.length;
    let directedTies = 0;
    let mutualPairs = 0;
    for (let i = 0; i < n; i += 1) {
      for (let j = 0; j < n; j += 1) {
        if (i !== j && matrix[i][j] > 0) directedTies += 1;
        if (i < j && matrix[i][j] > 0 && matrix[j][i] > 0) mutualPairs += 1;
      }
    }
    const possiblePairs = n * (n - 1) / 2;
    return {
      directedTies,
      mutualPairs,
      possiblePairs,
      mutualDensity: possiblePairs ? mutualPairs / possiblePairs : null,
      reciprocity: directedTies ? 2 * mutualPairs / directedTies : null
    };
  }

  function graphComponents(adjacency) {
    const seen = new Set();
    const groups = [];
    adjacency.forEach((_, start) => {
      if (seen.has(start)) return;
      const group = [start];
      seen.add(start);
      for (let cursor = 0; cursor < group.length; cursor += 1) {
        adjacency[group[cursor]].forEach((next) => {
          if (!seen.has(next)) { seen.add(next); group.push(next); }
        });
      }
      groups.push(group.sort((a, b) => a - b));
    });
    return groups;
  }

  // Girvan–Newman: recompute unweighted edge betweenness after each removal,
  // choose the partition with maximum modularity on the ORIGINAL graph.
  function detectTeamCommunities(adjacency) {
    const degrees = adjacency.map(neighbors => neighbors.size);
    const edgeCount = degrees.reduce((a, b) => a + b, 0) / 2;
    let best = graphComponents(adjacency);
    if (!edgeCount) return best;
    const modularity = (groups) => groups.reduce((score, group) => {
      const members = new Set(group);
      const degreeSum = group.reduce((sum, i) => sum + degrees[i], 0);
      const internal = group.reduce((sum, i) => sum + [...adjacency[i]].filter(j => members.has(j)).length, 0) / 2;
      return score + internal / edgeCount - (degreeSum / (2 * edgeCount)) ** 2;
    }, 0);
    let bestScore = modularity(best);
    const working = adjacency.map(neighbors => new Set(neighbors));
    for (let removed = 0; removed < edgeCount; removed += 1) {
      const scores = new Map();
      working.forEach((_, source) => {
        const predecessors = working.map(() => []);
        const distance = working.map(() => -1);
        const paths = working.map(() => 0);
        const dependency = working.map(() => 0);
        const queue = [source];
        distance[source] = 0;
        paths[source] = 1;
        for (let cursor = 0; cursor < queue.length; cursor += 1) {
          const v = queue[cursor];
          working[v].forEach(w => {
            if (distance[w] < 0) { distance[w] = distance[v] + 1; queue.push(w); }
            if (distance[w] === distance[v] + 1) { paths[w] += paths[v]; predecessors[w].push(v); }
          });
        }
        for (let cursor = queue.length - 1; cursor >= 0; cursor -= 1) {
          const w = queue[cursor];
          predecessors[w].forEach(v => {
            const contribution = paths[v] / paths[w] * (1 + dependency[w]);
            const key = `${Math.min(v, w)},${Math.max(v, w)}`;
            scores.set(key, (scores.get(key) || 0) + contribution);
            dependency[v] += contribution;
          });
        }
      });
      // Stable index order resolves equal scores; ties can yield other valid partitions.
      let chosen = null;
      let maximum = -1;
      working.forEach((neighbors, i) => [...neighbors].sort((a, b) => a - b).forEach(j => {
        if (i < j && scores.get(`${i},${j}`) > maximum + 1e-10) {
          maximum = scores.get(`${i},${j}`); chosen = [i, j];
        }
      }));
      if (!chosen) break;
      working[chosen[0]].delete(chosen[1]);
      working[chosen[1]].delete(chosen[0]);
      const groups = graphComponents(working);
      const score = modularity(groups);
      if (score > bestScore + 1e-10) { bestScore = score; best = groups; }
    }
    return best;
  }

  function computeTeamStructure(matrix) {
    const adjacency = matrix.map(() => new Set());
    matrix.forEach((row, i) => row.forEach((value, j) => {
      if (i !== j && value > 0 && matrix[j][i] > 0) adjacency[i].add(j);
    }));
    const components = graphComponents(adjacency);
    const isolated = adjacency.flatMap((neighbors, i) => neighbors.size ? [] : [i]);
    const communities = detectTeamCommunities(adjacency).filter(group => group.some(i => adjacency[i].size));
    let diameter = matrix.length > 1 && components.length === 1 ? 0 : null;
    if (diameter !== null) {
      adjacency.forEach((_, source) => {
        const distances = adjacency.map(() => -1);
        const queue = [source];
        distances[source] = 0;
        for (let cursor = 0; cursor < queue.length; cursor += 1) {
          const v = queue[cursor];
          adjacency[v].forEach(w => {
            if (distances[w] < 0) { distances[w] = distances[v] + 1; queue.push(w); }
          });
        }
        diameter = Math.max(diameter, ...distances);
      });
    }
    return { components, isolated, communities, diameter,
      largest: Math.max(0, ...components.map(group => group.length)),
      reciprocal: matrix.map((row, i) => row.map((_, j) => adjacency[i].has(j) ? 1 : 0)) };
  }

  function describeTeamStructure(structure, names) {
    const n = names.length;
    if (n < 2) return {
      tone: 'neutral', title: 'Dati insufficienti per leggere il gruppo',
      explanation: 'Servono almeno due giocatrici nel CSV per osservare le relazioni.',
      next: 'Verifica che siano state raccolte e importate le risposte della squadra.'
    };
    if (structure.isolated.length === n) return {
      tone: 'attention', title: 'Non emergono scelte positive ricambiate',
      explanation: 'In questa vista nessuna coppia si sceglie in entrambe le direzioni. Le eventuali scelte a senso unico non compaiono in questo grafo.',
      next: 'Controlla le risposte e le scelte non ricambiate prima di interpretare il risultato: assenza di reciprocità osservata non significa assenza di rapporti.'
    };
    if (structure.components.length === 1) return {
      tone: 'connected', title: 'Tutte le giocatrici sono collegate: un segnale positivo',
      explanation: `Tutte le ${n} giocatrici fanno parte della stessa rete di scelte ricambiate, direttamente o attraverso altre compagne. Nessuna resta senza un collegamento reciproco.`,
      next: structure.communities.length > 1
        ? 'Ci sono sottogruppi, ma restano collegati tra loro: la loro presenza, da sola, non indica un problema. Esamina anche chi tiene in contatto i sottogruppi.'
        : 'La rete comprende tutte. Per capire come sta la squadra, considera anche le scelte negative e il contesto delle risposte.'
    };
    const linkedGroups = structure.components.filter(group => group.length > 1);
    const isolatedNames = structure.isolated.map(index => names[index]).join(', ');
    return {
      tone: 'attention',
      title: linkedGroups.length > 1 ? 'Emergono gruppi senza collegamenti reciproci tra loro' : 'I legami ricambiati non coinvolgono tutte',
      explanation: [
        linkedGroups.length > 1 ? `Ci sono ${linkedGroups.length} gruppi collegati al proprio interno, ma separati dagli altri nel grafo. Il più grande comprende ${structure.largest} giocatrici su ${n}.` : `La rete principale comprende ${structure.largest} giocatrici su ${n}.`,
        isolatedNames ? `Senza scelte ricambiate in questa vista: ${isolatedNames}.` : 'Ogni giocatrice ha almeno una scelta ricambiata, ma non c’è un percorso che unisca tutta la squadra.'
      ].join(' '),
      next: 'Da approfondire: quali rapporti collegano questi gruppi nella vita di squadra? Confronta il grafo con le risposte individuali e con ciò che osservi in allenamento; non etichettare le giocatrici come escluse.'
    };
  }

  function renderTeamSummary(analysis, category = 'Totale', container) {
    const summaryEl = container;
    summaryEl.replaceChildren();
    const header = document.createElement('div');
    header.className = 'team-summary-header';
    const heading = document.createElement('h2');
    heading.textContent = 'Coesione: relazioni nella squadra';
    const datasetName = document.createElement('p');
    datasetName.className = 'note';
    datasetName.textContent = `${datasets.find(dataset => dataset.analysis === analysis)?.name || 'Rilevazione corrente'} · ${analysis.names.length} atlete presenti nel CSV · scelte positive reciproche`;
    const filters = document.createElement('div');
    filters.className = 'team-category-filters';
    filters.setAttribute('role', 'group');
    filters.setAttribute('aria-label', 'Relazioni da analizzare');
    ['Totale', 'Sociali', 'Tecniche', 'Attitudinali'].forEach(value => {
      const button = document.createElement('button');
      button.type = 'button';
      button.textContent = value;
      button.setAttribute('aria-pressed', String(value === category));
      button.addEventListener('click', () => renderTeamSummary(analysis, value, container));
      filters.appendChild(button);
    });
    const scope = document.createElement('p');
    scope.className = 'note';
    scope.textContent = category === 'Totale'
      ? 'Totale: unisce le scelte sociali, tecniche e attitudinali. Due giocatrici possono ricambiarsi anche in categorie diverse.'
      : `${category}: considera solo le scelte di questa categoria, per distinguere i diversi contesti delle relazioni.`;
    header.append(heading, datasetName, filters, scope);
    summaryEl.appendChild(header);
    const questionCount = analysis.questionMeta.filter(meta => meta.positive && CATEGORIES.includes(meta.category) && (category === 'Totale' || meta.category === category)).length;
    if (!questionCount) {
      const empty = document.createElement('p');
      empty.className = 'team-summary-wide note';
      empty.textContent = `Nessuna domanda positiva riconosciuta nella categoria ${category}. Indicatori non disponibili: scegli un’altra categoria.`;
      summaryEl.appendChild(empty);
      return;
    }
    const matrix = category === 'Totale' ? analysis.matrices.posMatrix : analysis.matrices.positiveByCategory[category];
    const structure = computeTeamStructure(matrix);
    const n = analysis.names.length;
    const reading = describeTeamStructure(structure, analysis.names);
    const overview = document.createElement('section');
    overview.className = `team-reading team-reading-${reading.tone}`;
    const readingTitle = document.createElement('h3'); readingTitle.textContent = reading.title;
    const explanation = document.createElement('p'); explanation.textContent = reading.explanation;
    const next = document.createElement('p'); next.textContent = reading.next;
    const limit = document.createElement('p'); limit.className = 'note';
    limit.textContent = 'Questa lettura riguarda i collegamenti osservati nel questionario: non è un giudizio complessivo sul benessere o sul funzionamento della squadra.';
    overview.append(readingTitle, explanation, next, limit);
    summaryEl.appendChild(overview);
    const graphDetails = document.createElement('section');
    graphDetails.className = 'team-summary-wide team-graph';
    const graphTitle = document.createElement('h3');
    graphTitle.textContent = 'Comunità e collegamenti';
    graphDetails.appendChild(graphTitle);
    let canvas = null;
    const colors = ['#4477aa', '#ee9944', '#228866', '#aa3377', '#8877bb', '#66aacc', '#aa7744', '#999933'];
    const memberships = analysis.names.map(() => null);
    structure.communities.forEach((group, index) => group.forEach(i => { memberships[i] = index; }));
    const showGraph = () => {
      if (canvas) return;
      const network = renderNetworkSection({
        title: category === 'Totale' ? 'Relazioni complessive' : `Relazioni ${category.toLowerCase()}`,
        note: 'Colori = comunità, grigio = nessun legame reciproco osservato. Dimensione = numero di collegamenti. Il filtro di forza modifica solo il grafo; gli indicatori descrivono la rete completa della vista selezionata.',
        names: analysis.names, matrix: structure.reciprocal, strengthMatrix: buildForzaMatrix(matrix),
        nodePalette: PALETTE.network, edgePalette: ['#aebcc5', '#334e68'], toggleId: undefined,
        nodeColors: memberships.map(group => group === null ? '#b8bec5' : colors[group % colors.length]),
        nodeGroups: memberships
      });
      network.querySelector('.network-legend .legend-row').remove();
      graphDetails.appendChild(network);
      canvas = network.querySelector('canvas');
    };
    const focusPlayer = index => {
      showGraph();
      canvas._networkState.selectedIndex = index;
      canvas._networkState.onSelectionChange();
      graphDetails.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    };
    const card = (title, value, note) => {
      const el = document.createElement('div');
      el.className = 'summary-card';
      const titleEl = document.createElement('span'); titleEl.className = 'label'; titleEl.textContent = title;
      const valueEl = document.createElement('strong'); valueEl.textContent = value;
      const noteEl = document.createElement('small'); noteEl.textContent = note;
      el.append(titleEl, valueEl, noteEl); summaryEl.appendChild(el); return el;
    };
    card('Sottogruppi rilevati', String(structure.communities.length), 'Sottogruppi individuati nei legami. Le giocatrici senza legami sono conteggiate separatamente.');
    card('Distanza tra compagne', n < 2 ? 'Non applicabile' : structure.diameter === null ? 'Rete disconnessa' : `${structure.diameter} passaggi`,
      structure.diameter === null ? `${structure.components.length} componenti separate: non tutte le giocatrici sono raggiungibili tra loro.` : 'Massimo dei percorsi più brevi tra due giocatrici.');
    card('Rete principale', `${structure.largest} su ${n}`, 'Giocatrici raggiungibili nella stessa rete, anche attraverso altre compagne.');
    const isolatedCard = card('Senza scelte ricambiate', String(structure.isolated.length), 'Nella vista selezionata; non equivale a essere escluse dalla squadra.');
    const playerButton = index => {
      const button = document.createElement('button'); button.type = 'button'; button.className = 'team-player-link';
      button.textContent = analysis.names[index]; button.addEventListener('click', () => focusPlayer(index)); return button;
    };
    if (structure.isolated.length) {
      const names = document.createElement('div');
      structure.isolated.forEach(index => names.appendChild(playerButton(index)));
      isolatedCard.appendChild(names);
    }
    const legend = document.createElement('div'); legend.className = 'team-community-legend';
    structure.communities.forEach((group, index) => {
      const entry = document.createElement('div');
      const title = document.createElement('strong'); title.textContent = `C${index + 1} · ${group.length} atlete`;
      title.style.borderLeft = `6px solid ${colors[index % colors.length]}`;
      title.style.paddingLeft = '.5rem'; entry.appendChild(title);
      group.forEach(i => entry.appendChild(playerButton(i))); legend.appendChild(entry);
    });
    graphDetails.appendChild(legend);
    summaryEl.appendChild(graphDetails);
    showGraph();
    const metrics = computeRelationMetrics(matrix);
    const method = document.createElement('section'); method.className = 'summary-method';
    method.innerHTML = `<h3>Indicatori di dettaglio · metodo e fonti</h3>
      <p>Densità dei legami reciproci: <strong>${metrics.mutualDensity === null ? 'Non applicabile' : formatPercent(metrics.mutualDensity)}</strong> (${metrics.mutualPairs} coppie / ${metrics.possiblePairs} possibili). Reciprocità: <strong>${metrics.reciprocity === null ? 'Non applicabile' : formatPercent(metrics.reciprocity)}</strong> (${2 * metrics.mutualPairs} legami diretti ricambiati / ${metrics.directedTies} osservati).</p>
      <p>La rete usa ${questionCount} domande positive ${category === 'Totale' ? 'di tutte le categorie riconosciute' : 'della categoria selezionata'}. Basta una scelta in entrambe le direzioni, anche in domande diverse${category === 'Totale' ? ' e in categorie diverse' : ' della stessa categoria'}. I legami sono binari per questi indicatori; la forza nel grafo considera le ripetizioni.</p>
      <p>Le comunità sono individuate con Girvan–Newman: rimozione progressiva dei legami con maggiore edge betweenness, ricalcolata a ogni passo, e scelta della partizione con modularità massima. A parità di risultato viene conservata la prima partizione; i pareggi tra legami seguono l’ordine delle atlete nel CSV. Le comunità sono esplorative, non gruppi certi. Le componenti sono invece parti senza alcun collegamento reciproco tra loro, incluse le singole giocatrici senza legami. Queste ultime sono escluse dal conteggio delle comunità e mostrate a parte.</p>
      <p>Diametro e comunità si ispirano a <a href="https://journals.plos.org/plosone/article?id=10.1371/journal.pone.0194656" target="_blank" rel="noopener noreferrer">van den Bos et al. (2018)</a>, studio su classi scolastiche. Algoritmo: <a href="https://doi.org/10.1103/PhysRevE.69.026113" target="_blank" rel="noopener noreferrer">Newman e Girvan (2004)</a>. Componente più grande e conteggio senza legami sono riepiloghi descrittivi complementari, non scale validate di coesione sportiva. Definizione della reciprocità: <a href="https://doi.org/10.1007/s11121-011-0229-2" target="_blank" rel="noopener noreferrer">Gest et al. (2011)</a>.</p>
      <p>Nessun voto unico o fascia bassa/media/alta. Numero di atlete, domande e limiti alle nomine condizionano gli indicatori (<a href="https://www.sciencedirect.com/science/article/pii/S0378873308000257" target="_blank" rel="noopener noreferrer">Faust, 2008</a>). Il CSV include solo le atlete riconosciute: risposte mancanti non sono prove di assenza di relazioni. I confronti richiedono condizioni di raccolta comparabili.</p>`;
    summaryEl.appendChild(method);
  }

  function updateSummary(analysis) {
    summaryEl.replaceChildren();
    const count = document.createElement("span");
    count.textContent = `${analysis.names.length} atlete · ${analysis.rows.length} risposte`;
    summaryEl.appendChild(count);

    const warnings = [];
    if (analysis.warnings.unknownSelections.length) {
      warnings.push(`Nomi fuori lista: ${analysis.warnings.unknownSelections.join(", ")}`);
    }
    if (analysis.warnings.missingCategories.length) {
      warnings.push("Alcune domande non sono mappate alle categorie.");
    }
    if (warnings.length) {
      setStatus(warnings.join(" "), true);
    }
  }

  function getCurrentDataset() {
    return datasets.find((dataset) => dataset.id === currentDatasetId) || null;
  }

  function removeDataset(id) {
    const index = datasets.findIndex((dataset) => dataset.id === id);
    if (index === -1) {
      return;
    }
    datasets.splice(index, 1);
    visibleDatasetIds.delete(id);
    saveDatasets();
    if (!datasets.length) {
      currentDatasetId = null;
      currentAnalysis = null;
      summaryEl.classList.add("hidden");
      viewsEl.classList.add("hidden");
      viewContainer.innerHTML = "";
      datasetBox.classList.add("hidden");
      saveDatasetState();
      setStatus("Dataset rimosso.", false);
      return;
    }
    const nextId = datasets.some((dataset) => dataset.id === currentDatasetId) ? currentDatasetId : datasets[0].id;
    setCurrentDataset(nextId, { persist: false });
    setStatus("Dataset rimosso.", false);
  }

  function ensureVisibleDatasetIds() {
    if (IS_EXPORT_MODE) {
      return false;
    }
    const validIds = new Set(datasets.map((dataset) => dataset.id));
    let changed = false;
    visibleDatasetIds.forEach((id) => {
      if (!validIds.has(id)) {
        visibleDatasetIds.delete(id);
        changed = true;
      }
    });
    if (!visibleDatasetIds.size && !hasVisibleState) {
      datasets.forEach((dataset) => visibleDatasetIds.add(dataset.id));
      changed = true;
    }
    return changed;
  }

  function getVisibleDatasetIds() {
    if (IS_EXPORT_MODE) {
      return new Set(datasets.map((dataset) => dataset.id));
    }
    ensureVisibleDatasetIds();
    return new Set(visibleDatasetIds);
  }

  function getVisibleDatasets() {
    const visibleIds = getVisibleDatasetIds();
    return datasets.filter((dataset) => visibleIds.has(dataset.id));
  }

  function updateDatasetManager() {
    if (!datasetManager) {
      return;
    }
    datasetManager.textContent = "";
    if (!datasets.length) {
      return;
    }
    const visibleIds = getVisibleDatasetIds();
    const list = document.createElement("div");
    list.className = "dataset-manager-grid";
    datasets.forEach((dataset) => {
      const row = document.createElement("div");
      row.className = "dataset-manager-item";

      const toggleLabel = document.createElement("label");
      toggleLabel.className = "dataset-manager-toggle";
      const checkbox = document.createElement("input");
      checkbox.type = "checkbox";
      checkbox.checked = visibleIds.has(dataset.id);
      checkbox.addEventListener("change", () => {
        if (checkbox.checked) {
          visibleDatasetIds.add(dataset.id);
        } else {
          visibleDatasetIds.delete(dataset.id);
        }
        hasVisibleState = true;
        const active = getActiveView() || "responses";
        updateDatasetControls();
        renderView(active);
      });
      const name = document.createElement("span");
      name.textContent = dataset.name;
      toggleLabel.appendChild(checkbox);
      toggleLabel.appendChild(name);

      const orderGroup = document.createElement("div");
      orderGroup.className = "dataset-manager-order";
      const radioA = document.createElement("input");
      radioA.type = "radio";
      radioA.name = "dataset-order-a";
      radioA.value = dataset.id;
      radioA.checked = compareSelectA.value === dataset.id;
      radioA.addEventListener("change", () => {
        if (!visibleDatasetIds.has(dataset.id)) {
          visibleDatasetIds.add(dataset.id);
          checkbox.checked = true;
          hasVisibleState = true;
        }
        compareSelectA.value = dataset.id;
        ensureCompareSelection();
        const active = getActiveView() || "responses";
        renderView(active);
        saveDatasetState();
        updateDatasetManager();
      });
      const labelA = document.createElement("label");
      labelA.appendChild(radioA);
      labelA.appendChild(document.createTextNode("A"));

      const radioB = document.createElement("input");
      radioB.type = "radio";
      radioB.name = "dataset-order-b";
      radioB.value = dataset.id;
      radioB.checked = compareSelectB.value === dataset.id;
      radioB.addEventListener("change", () => {
        if (!visibleDatasetIds.has(dataset.id)) {
          visibleDatasetIds.add(dataset.id);
          checkbox.checked = true;
          hasVisibleState = true;
        }
        compareSelectB.value = dataset.id;
        ensureCompareSelection();
        const active = getActiveView() || "responses";
        renderView(active);
        saveDatasetState();
        updateDatasetManager();
      });
      const labelB = document.createElement("label");
      labelB.appendChild(radioB);
      labelB.appendChild(document.createTextNode("B"));

      orderGroup.appendChild(labelA);
      orderGroup.appendChild(labelB);

      const removeButton = document.createElement("button");
      removeButton.type = "button";
      removeButton.className = "dataset-remove";
      removeButton.setAttribute("aria-label", `Rimuovi dataset ${dataset.name}`);
      removeButton.title = `Rimuovi dataset ${dataset.name}`;
      removeButton.innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d="M4 7h16M9 7V4h6v3m3 0-1 13H7L6 7m4 4v5m4-5v5" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></svg>';
      removeButton.addEventListener("click", () => removeDataset(dataset.id));

      row.appendChild(toggleLabel);
      row.appendChild(orderGroup);
      row.appendChild(removeButton);
      list.appendChild(row);
    });
    datasetManager.appendChild(list);
  }

  function setCurrentDataset(id, options = {}) {
    const { persist = true, includeInComparison = false } = options;
    const visibleIds = getVisibleDatasetIds();
    let targetId = id;
    if (visibleIds.size && !visibleIds.has(targetId)) {
      const fallback = datasets.find((entry) => visibleIds.has(entry.id));
      targetId = fallback ? fallback.id : id;
    }
    const dataset = datasets.find((entry) => entry.id === targetId);
    if (!dataset) {
      return;
    }
    currentDatasetId = dataset.id;
    currentAnalysis = dataset.analysis;
    updateDatasetControls();
    if (includeInComparison && !IS_EXPORT_MODE) {
      selectNewDatasetForComparison(dataset.id);
    }
    if (!isRestoringDatasets) {
      saveDatasetState();
    }
    updateSummary(dataset.analysis);
    summaryEl.classList.remove("hidden");
    viewsEl.classList.remove("hidden");
    const selectedView = getActiveView() || restoreView() || "responses";
    renderView(selectedView);
    tabs.forEach((btn) => btn.classList.remove("active"));
    const activeTab = tabs.find((btn) => btn.dataset.view === selectedView) || tabs[0];
    activeTab.classList.add("active");
    setStatus(
      `Caricato: ${dataset.analysis.rows.length} risposte, ${dataset.analysis.names.length} atlete. (${dataset.name})`,
      false
    );
    applyExportModeUI();
  }

  function selectNewDatasetForComparison(id) {
    const visible = getVisibleDatasets();
    if (visible.length < 2 || !visible.some(dataset => dataset.id === id)) return;
    if (compareSelectA.value === id) {
      compareSelectA.value = visible.find(dataset => dataset.id !== id).id;
    }
    compareSelectB.value = id;
    updateDatasetManager();
  }

  function updateDatasetControls() {
    if (!datasets.length) {
      datasetBox.classList.add("hidden");
      return;
    }
    datasetBox.classList.remove("hidden");
    const visibleIds = getVisibleDatasetIds();
    const visibleDatasets = getVisibleDatasets();
    updateDatasetManager();
    if (!visibleDatasets.length) {
      currentDatasetId = null;
      currentAnalysis = null;
      summaryEl.classList.add("hidden");
      viewsEl.classList.add("hidden");
      viewContainer.classList.add("hidden");
      compareRow.classList.add("hidden");
      compareNote.classList.add("hidden");
      compareSelectA.value = "";
      compareSelectB.value = "";
      compareSelectA.selectedIndex = -1;
      compareSelectB.selectedIndex = -1;
      if (!isRestoringDatasets) {
        saveDatasetState();
      }
      return;
    }
    if (currentDatasetId && !visibleIds.has(currentDatasetId)) {
      setCurrentDataset(visibleDatasets[0].id, { persist: false });
      return;
    }
    viewContainer.classList.remove("hidden");
    populateDatasetSelect(datasetSelect, currentDatasetId, visibleDatasets);
    populateDatasetSelect(compareSelectA, compareSelectA.value, visibleDatasets);
    populateDatasetSelect(compareSelectB, compareSelectB.value, visibleDatasets);
    ensureCompareSelection();
    const showCompare = visibleDatasets.length >= 2;
    compareRow.classList.toggle("hidden", !showCompare);
    compareNote.classList.toggle("hidden", !showCompare);
    compareSelectA.disabled = !showCompare;
    compareSelectB.disabled = !showCompare;
    if (!isRestoringDatasets) {
      saveDatasetState();
    }
    applyExportModeUI();
  }

  function applyExportModeUI() {
    if (!IS_EXPORT_MODE) {
      return;
    }
    const panel = document.querySelector(".upload-panel");
    if (!panel) {
      return;
    }
    const title = panel.querySelector("h2");
    if (title) {
      title.textContent = "Dataset caricati";
    }
    const description = panel.querySelector("p");
    if (description) {
      description.textContent = "Seleziona uno o due dataset da visualizzare.";
    }
    if (analysisSection) {
      analysisSection.classList.remove("hidden");
    }
    if (generatorSection) {
      generatorSection.classList.add("hidden");
    }
    if (mainTabs.length) {
      mainTabs.forEach((btn) => {
        btn.classList.toggle("active", btn.dataset.main === "analysis");
        btn.classList.add("hidden");
      });
    }
    panel.querySelectorAll(
      "button, .export-box, .import-box, .tw-form-box, .upload-row, .dataset-row, #compare-row, #compare-note, #status, #file-input, #import-code, #export-link"
    ).forEach((el) => {
      el.classList.add("hidden");
    });
    let picker = panel.querySelector(".dataset-picker");
    if (!picker) {
      picker = document.createElement("div");
      picker.className = "dataset-picker";
      panel.appendChild(picker);
    }
    picker.innerHTML = "";
    if (!datasets.length) {
      const empty = document.createElement("p");
      empty.className = "note";
      empty.textContent = "Nessun dataset.";
      picker.appendChild(empty);
      return;
    }
    const selectedIds = new Set(getExportSelectedIds());
    datasets.forEach((dataset) => {
      const label = document.createElement("label");
      label.className = "dataset-option";
      const checkbox = document.createElement("input");
      checkbox.type = "checkbox";
      checkbox.value = dataset.id;
      checkbox.checked = selectedIds.has(dataset.id);
      checkbox.addEventListener("change", () => {
        handleExportCheckboxChange(picker, checkbox);
      });
      const name = document.createElement("span");
      name.textContent = dataset.name;
      label.appendChild(checkbox);
      label.appendChild(name);
      picker.appendChild(label);
    });
    if (selectedIds.size) {
      summaryEl.classList.remove("hidden");
      viewsEl.classList.remove("hidden");
      viewContainer.classList.remove("hidden");
    }
  }

  function getExportSelectedIds() {
    const ids = [];
    if (compareSelectA?.value) {
      ids.push(compareSelectA.value);
    }
    if (compareSelectB?.value && compareSelectB.value !== compareSelectA.value) {
      ids.push(compareSelectB.value);
    }
    if (!ids.length && currentDatasetId) {
      ids.push(currentDatasetId);
    }
    return ids;
  }

  function handleExportCheckboxChange(container, changed) {
    const inputs = Array.from(container.querySelectorAll("input[type=\"checkbox\"]"));
    const selected = inputs.filter((input) => input.checked).map((input) => input.value);
    applyExportSelection(selected);
  }

  function orderByExport(ids) {
    if (!IS_EXPORT_MODE || !EXPORT_ORDER || !EXPORT_ORDER.length) {
      return ids.slice();
    }
    const orderMap = new Map(EXPORT_ORDER.map((id, index) => [id, index]));
    return ids
      .map((id, index) => ({
        id,
        index,
        order: orderMap.has(id) ? orderMap.get(id) : Number.MAX_SAFE_INTEGER
      }))
      .sort((a, b) => (a.order === b.order ? a.index - b.index : a.order - b.order))
      .map((entry) => entry.id);
  }

  function applyExportSelection(ids) {
    const unique = Array.from(new Set(ids));
    if (!unique.length) {
      currentDatasetId = null;
      currentAnalysis = null;
      compareSelectA.value = "";
      compareSelectB.value = "";
      compareSelectA.selectedIndex = -1;
      compareSelectB.selectedIndex = -1;
      summaryEl.classList.add("hidden");
      viewsEl.classList.add("hidden");
      viewContainer.classList.add("hidden");
      return;
    }
    summaryEl.classList.remove("hidden");
    viewsEl.classList.remove("hidden");
    viewContainer.classList.remove("hidden");
    if (unique.length === 1) {
      compareSelectA.value = unique[0];
      compareSelectB.value = unique[0];
      setCurrentDataset(unique[0], { persist: false });
      return;
    }
    const ordered = orderByExport(unique);
    compareSelectA.value = ordered[0];
    compareSelectB.value = ordered[1];
    setCurrentDataset(ordered[0], { persist: false });
  }

  function populateDatasetSelect(select, selectedId, source = datasets) {
    select.textContent = "";
    source.forEach((dataset) => {
      const option = document.createElement("option");
      option.value = dataset.id;
      option.textContent = dataset.name;
      select.appendChild(option);
    });
    const targetId = source.some((dataset) => dataset.id === selectedId)
      ? selectedId
      : source[0]?.id;
    if (targetId) {
      select.value = targetId;
    }
  }

  function ensureCompareSelection() {
    if (IS_EXPORT_MODE) {
      return;
    }
    const visibleDatasets = getVisibleDatasets();
    if (visibleDatasets.length < 2) {
      if (visibleDatasets.length === 1) {
        compareSelectA.value = visibleDatasets[0].id;
        compareSelectB.value = visibleDatasets[0].id;
      }
      return;
    }
    const visibleIds = visibleDatasets.map((dataset) => dataset.id);
    if (!visibleIds.includes(compareSelectA.value)) {
      compareSelectA.value = visibleIds[0];
    }
    if (!visibleIds.includes(compareSelectB.value)) {
      compareSelectB.value = visibleIds[1] || visibleIds[0];
    }
    if (compareSelectA.value === compareSelectB.value) {
      const alternative = visibleIds.find((id) => id !== compareSelectA.value);
      if (alternative) {
        compareSelectB.value = alternative;
      }
    }
  }

  function getActiveView() {
    const active = tabs.find((tab) => tab.classList.contains("active"));
    return active ? active.dataset.view : null;
  }

  function renderView(view) {
    viewContainer.innerHTML = "";
    const compareDatasets = getCompareDatasets();
    if (!currentAnalysis && !compareDatasets) {
      return;
    }

    if (view === "confronto") {
      viewContainer.classList.remove("dual-view");
      viewContainer.appendChild(renderCompareSection());
      return;
    }

    if (compareDatasets && view === "giocatrice") {
      viewContainer.classList.remove("dual-view");
      viewContainer.appendChild(renderPlayerComparison(compareDatasets));
      return;
    }

    if (compareDatasets) {
      renderDualView(view, compareDatasets);
      return;
    }

    viewContainer.classList.remove("dual-view");
    if (!renderers.has(view)) {
      renderers.set(view, createRenderer(view));
    }
      renderers.get(view)(currentAnalysis, viewContainer);
  }

  function computeReciprocityIndex(matrix) {
    const rowTotals = sumRows(matrix);
    const denom = matrix.length - 1;
    if (denom <= 0) {
      return 0;
    }
    const total = rowTotals.reduce((acc, value) => acc + value / denom, 0);
    return total / rowTotals.length;
  }

  function createRenderer(view) {
    switch (view) {
      case "coesione":
        return (analysis, container) => {
          const dashboard = document.createElement("div");
          dashboard.className = "team-dashboard";
          container.appendChild(dashboard);
          renderTeamSummary(analysis, "Totale", dashboard);
        };
      case "matrix-pos":
        return (analysis, container) => {
          container.appendChild(renderMatrixSection(
            "Matrice positiva",
            "Conta quante volte ogni atleta ha scelto positivamente un'altra.",
            analysis.names,
            analysis.matrices.posMatrix,
            analysis.totals.posRowSum,
            analysis.totals.posColSum,
            "Totale scelte fatte",
            {
              matrix: { palette: PALETTE.posMatrix, scope: "matrix" },
              totals: { palette: PALETTE.posTotals, scope: "totals" }
            },
            true,
            "Totale scelte ricevute"
          ));
          appendNetworkForView(analysis, container, view);
        };
      case "capitano":
        return (analysis, container) => {
          container.appendChild(renderCaptainSection(analysis));
        };
      case "giocatrice":
        return (analysis, container) => {
          container.appendChild(renderPlayerSection(analysis));
        };
      case "responses":
        return (analysis, container) => {
          container.appendChild(renderResponsesSection(analysis));
        };
      case "top-domande":
        return (analysis, container) => {
          container.appendChild(renderTopQuestionsSection(analysis));
        };
      case "top-ricevute":
        return (analysis, container) => {
          container.appendChild(renderTopRecipientsSection(analysis));
        };
      case "matrix-neg":
        return (analysis, container) => {
          container.appendChild(renderMatrixSection(
            "Matrice negativa",
            "Conta quante volte ogni atleta ha indicato negativamente un'altra.",
            analysis.names,
            analysis.matrices.negMatrix,
            analysis.totals.negRowSum,
            analysis.totals.negColSum,
            "Totale scelte fatte",
            {
              matrix: { palette: PALETTE.negMatrix, scope: "matrix" },
              totals: { palette: PALETTE.negTotals, scope: "totals" }
            },
            true,
            "Totale scelte ricevute"
          ));
          appendNetworkForView(analysis, container, view);
        };
      case "reciproci-pos":
        return (analysis, container) => {
          container.appendChild(renderReciprociSection(
            "Reciproci positivi",
            "1 indica una scelta reciproca positiva.",
            analysis.names,
            analysis.matrices.reciprociPos,
            {
              matrix: { palette: PALETTE.posMatrix, scope: "matrix" },
              totals: { palette: PALETTE.posTotals, scope: "totals" }
            }
          ));
          container.appendChild(renderNetworkSection({
            title: "Rete dei reciproci positivi",
            note: "Il grafo mostra solo i legami reciproci positivi.",
            names: analysis.names,
            matrix: analysis.matrices.reciprociPos,
            strengthMatrix: analysis.matrices.forzaLegami,
            nodePalette: PALETTE.network,
            edgePalette: ["#d5d8dc", "#1a9850"],
            toggleId: "link-strength-toggle-pos"
          }));
        };
      case "reciproci-neg":
        return (analysis, container) => {
          container.appendChild(renderReciprociSection(
            "Reciproci negativi",
            "1 indica un reciproco negativo.",
            analysis.names,
            analysis.matrices.reciprociNeg,
            {
              matrix: { palette: PALETTE.negMatrix, scope: "matrix" },
              totals: { palette: PALETTE.negTotals, scope: "totals" }
            }
          ));
          container.appendChild(renderNetworkSection({
            title: "Rete dei reciproci negativi",
            note: "Il grafo mostra solo i legami reciproci negativi.",
            names: analysis.names,
            matrix: analysis.matrices.reciprociNeg,
            strengthMatrix: analysis.matrices.forzaAntagonismo,
            nodePalette: [...PALETTE.network].reverse(),
            edgePalette: ["#d5d8dc", "#d73027"],
            toggleId: "link-strength-toggle-neg"
          }));
        };
      case "forza-legami":
        return (analysis, container) => {
          container.appendChild(renderMatrixSection(
            "Forza legami",
            "Minimo tra scelte reciproche positive.",
            analysis.names,
            analysis.matrices.forzaLegami,
            analysis.totals.forzaLegamiRowSum,
            null,
            "Totale forza",
            {
              matrix: { palette: PALETTE.posMatrix, scope: "combined" },
              totals: { palette: PALETTE.posMatrix, scope: "combined" }
            },
            false
          ));
        };
      case "forza-antagonismo":
        return (analysis, container) => {
          container.appendChild(renderMatrixSection(
            "Forza antagonismo",
            "Minimo tra scelte reciproche negative.",
            analysis.names,
            analysis.matrices.forzaAntagonismo,
            analysis.totals.forzaAntagonismoRowSum,
            null,
            "Totale forza",
            {
              matrix: { palette: PALETTE.negMatrix, scope: "combined" },
              totals: { palette: PALETTE.negMatrix, scope: "combined" }
            },
            false
          ));
        };
      case "non-ricambiate":
        return (analysis, container) => {
          container.appendChild(renderMatrixSection(
            "Positive non ricambiate",
            "Scelte positive non ricambiate.",
            analysis.names,
            analysis.matrices.nonRicambiatePos,
            analysis.totals.nonRicambiateRowSum,
            analysis.totals.nonRicambiateColSum,
            "Positive date e non ricambiate",
            {
              matrix: { palette: PALETTE.nonRic, scope: "combined" },
              totals: { palette: PALETTE.nonRic, scope: "combined" }
            },
            true,
            "Positive ricevute non ricambiate"
          ));
        };
      case "riassunto":
        return (analysis, container) => {
          container.appendChild(renderSummarySection(analysis));
        };
      case "confronto":
        return (_, container) => {
          container.appendChild(renderCompareSection());
        };
      default:
        return () => undefined;
    }
  }

  function appendNetworkForView(analysis, container, view) {
    const config = getNetworkConfigForView(view, analysis);
    if (!config) {
      return;
    }
    container.appendChild(renderNetworkSection(config));
  }

  function getNetworkConfigForView(view, analysis) {
    const mapping = {
      "matrix-pos": {
        title: "Grafo scelte positive",
        note: "Il grafo mostra le scelte positive ricevute.",
        matrix: transposeMatrix(analysis.matrices.posMatrix),
        strengthMatrix: transposeMatrix(analysis.matrices.posMatrix),
        nodePalette: PALETTE.network,
        edgePalette: ["#d5d8dc", "#1a9850"]
      },
      "matrix-neg": {
        title: "Grafo scelte negative",
        note: "Il grafo mostra le scelte negative ricevute.",
        matrix: transposeMatrix(analysis.matrices.negMatrix),
        strengthMatrix: transposeMatrix(analysis.matrices.negMatrix),
        nodePalette: [...PALETTE.network].reverse(),
        edgePalette: ["#d5d8dc", "#d73027"]
      },
      "reciproci-pos": {
        title: "Rete dei reciproci positivi",
        note: "Il grafo mostra solo i legami reciproci positivi.",
        matrix: analysis.matrices.reciprociPos,
        strengthMatrix: analysis.matrices.forzaLegami,
        nodePalette: PALETTE.network,
        edgePalette: ["#d5d8dc", "#1a9850"]
      },
      "reciproci-neg": {
        title: "Rete dei reciproci negativi",
        note: "Il grafo mostra solo i legami reciproci negativi.",
        matrix: analysis.matrices.reciprociNeg,
        strengthMatrix: analysis.matrices.forzaAntagonismo,
        nodePalette: [...PALETTE.network].reverse(),
        edgePalette: ["#d5d8dc", "#d73027"]
      },
      "forza-legami": {
        title: "Grafo forza legami",
        note: "Il grafo usa la forza dei legami positivi.",
        matrix: analysis.matrices.forzaLegami,
        strengthMatrix: analysis.matrices.forzaLegami,
        nodePalette: PALETTE.network,
        edgePalette: ["#d5d8dc", "#1a9850"]
      },
      "forza-antagonismo": {
        title: "Grafo forza antagonismo",
        note: "Il grafo usa la forza delle relazioni negative.",
        matrix: analysis.matrices.forzaAntagonismo,
        strengthMatrix: analysis.matrices.forzaAntagonismo,
        nodePalette: [...PALETTE.network].reverse(),
        edgePalette: ["#d5d8dc", "#d73027"]
      },
      "non-ricambiate": {
        title: "Grafo positive non ricambiate",
        note: "Il grafo mostra le scelte positive non ricambiate.",
        matrix: analysis.matrices.nonRicambiatePos,
        strengthMatrix: analysis.matrices.nonRicambiatePos,
        nodePalette: PALETTE.network,
        edgePalette: ["#d5d8dc", "#1a9850"]
      },
      "responses": {
        title: "Grafo scelte positive",
        note: "Il grafo mostra le scelte positive tra atlete.",
        matrix: analysis.matrices.posMatrix,
        strengthMatrix: analysis.matrices.posMatrix,
        nodePalette: PALETTE.network,
        edgePalette: ["#d5d8dc", "#1a9850"]
      },
      "riassunto": {
        title: "Grafo scelte positive",
        note: "Il grafo mostra le scelte positive tra atlete.",
        matrix: analysis.matrices.posMatrix,
        strengthMatrix: analysis.matrices.posMatrix,
        nodePalette: PALETTE.network,
        edgePalette: ["#d5d8dc", "#1a9850"]
      }
    };

    const config = mapping[view];
    if (!config) {
      return null;
    }
    return {
      ...config,
      names: analysis.names,
      toggleId: `link-strength-toggle-${view}-${Math.random().toString(16).slice(2, 8)}`
    };
  }

  function transposeMatrix(matrix) {
    const size = matrix.length;
    if (!size) {
      return [];
    }
    const result = createMatrix(size, 0);
    for (let i = 0; i < size; i += 1) {
      for (let j = 0; j < size; j += 1) {
        result[j][i] = matrix[i][j];
      }
    }
    return result;
  }

  function getCompareDatasets() {
    const visibleDatasets = getVisibleDatasets();
    if (visibleDatasets.length < 2) {
      return null;
    }
    const datasetA = visibleDatasets.find((dataset) => dataset.id === compareSelectA.value);
    const datasetB = visibleDatasets.find((dataset) => dataset.id === compareSelectB.value);
    if (!datasetA || !datasetB || datasetA.id === datasetB.id) {
      return null;
    }
    return { datasetA, datasetB };
  }

  function renderDualView(view, { datasetA, datasetB }) {
    viewContainer.classList.add("dual-view");
    if (!renderers.has(view)) {
      renderers.set(view, createRenderer(view));
    }
    const renderer = renderers.get(view);
    const panels = [];
    [datasetA, datasetB].forEach((dataset) => {
      const panel = document.createElement("div");
      panel.className = "view-panel";
      const label = document.createElement("p");
      label.className = "note";
      label.textContent = dataset.name;
      panel.appendChild(label);
      renderer(dataset.analysis, panel);
      viewContainer.appendChild(panel);
      panels.push(panel);
    });
    if (panels.length === 2 && view !== "giocatrice" && view !== "capitano") {
      const legend = document.createElement("p");
      legend.className = "note";
      legend.textContent = "Le frecce nella vista B indicano la variazione rispetto ad A: verde per un miglioramento, rosso per un peggioramento. Le influenze sono confrontate per livello.";
      panels[1].insertBefore(legend, panels[1].children[1] || null);
      highlightDifferences(panels[0], panels[1]);
      syncDualScroll(panels[0], panels[1]);
      compareVisualSummaries(panels[0], panels[1]);
      let syncingControls = false;
      panels.forEach((panel, index) => {
        panel.addEventListener("click", event => {
          const button = event.target.closest(".team-category-filters button");
          if (!button || syncingControls) return;
          const matching = Array.from(panels[1 - index].querySelectorAll(".team-category-filters button"))
            .find(candidate => candidate.textContent === button.textContent);
          syncingControls = true;
          if (matching && matching.getAttribute("aria-pressed") !== "true") matching.click();
          syncingControls = false;
          refreshDualComparison();
        });
        panel.addEventListener("input", event => {
          if (!event.target.matches(".top-questions-controls input") || syncingControls) return;
          const other = panels[1 - index].querySelector(".top-questions-controls input");
          syncingControls = true;
          if (other) {
            other.value = event.target.value;
            other.dispatchEvent(new Event("input", { bubbles: true }));
          }
          syncingControls = false;
          refreshDualComparison();
        });
      });
    }
  }

  function refreshDualComparison() {
    const panels = viewContainer.querySelectorAll(":scope > .view-panel");
    if (panels.length !== 2) return;
    panels[1].querySelectorAll(".player-delta, .comparison-network-note").forEach(el => el.remove());
    highlightDifferences(panels[0], panels[1]);
    compareVisualSummaries(panels[0], panels[1]);
  }

  function highlightDifferences(panelA, panelB) {
    const tablesA = Array.from(panelA.querySelectorAll("table"));
    const tablesB = Array.from(panelB.querySelectorAll("table"));
    const count = Math.min(tablesA.length, tablesB.length);
    for (let i = 0; i < count; i += 1) {
      compareTables(tablesA[i], tablesB[i], panelB.querySelector("h2")?.textContent || "");
    }
  }

  function syncDualScroll(panelA, panelB) {
    const wrapsA = Array.from(panelA.querySelectorAll(".table-wrap"));
    const wrapsB = Array.from(panelB.querySelectorAll(".table-wrap"));
    const count = Math.min(wrapsA.length, wrapsB.length);
    for (let i = 0; i < count; i += 1) {
      attachScrollSync(wrapsA[i], wrapsB[i]);
    }
  }

  function attachScrollSync(elA, elB) {
    const key = "data-sync-attached";
    if (elA.getAttribute(key) && elB.getAttribute(key)) {
      return;
    }
    let isSyncing = false;
    const sync = (source, target) => {
      if (isSyncing) {
        return;
      }
      isSyncing = true;
      target.scrollLeft = source.scrollLeft;
      target.scrollTop = source.scrollTop;
      requestAnimationFrame(() => {
        isSyncing = false;
      });
    };
    elA.addEventListener("scroll", () => sync(elA, elB));
    elB.addEventListener("scroll", () => sync(elB, elA));
    elA.setAttribute(key, "true");
    elB.setAttribute(key, "true");
  }

  function comparisonValue(cell) {
    if (!cell) return null;
    const text = cell.textContent.trim().replace(",", ".");
    const levels = { assente: 0, bassa: 1, media: 2, alta: 3 };
    if (Object.hasOwn(levels, text.toLowerCase())) return levels[text.toLowerCase()];
    if (!/^-?\d+(?:\.\d+)?%?$/.test(text)) return null;
    return Number.parseFloat(text);
  }

  function lowerComparisonIsBetter(label, context = "") {
    return /negativ|antagonism|non ricambiat|(?:^|\s)[−-](?:\s|$|\s*\()/i.test(`${label} ${context}`);
  }

  function compareTables(tableA, tableB, context = "") {
    const headersA = Array.from(tableA.querySelectorAll("thead tr:last-child th"), cell => cell.textContent.trim());
    const headersB = Array.from(tableB.querySelectorAll("thead tr:last-child th"), cell => cell.textContent.trim());
    const rowsA = new Map(Array.from(tableA.querySelectorAll("tbody tr, tfoot tr"), row => [row.querySelector("th")?.textContent.trim(), row]));
    tableB.querySelectorAll("tbody tr, tfoot tr").forEach(rowB => {
      const rowA = rowsA.get(rowB.querySelector("th")?.textContent.trim());
      if (!rowA) return;
      const cellsA = Array.from(rowA.querySelectorAll("td"));
      const cellsB = Array.from(rowB.querySelectorAll("td"));
      cellsB.forEach((cellB, index) => {
        const header = headersB[index + 1] || "";
        const oldIndex = headersA.length === headersB.length && headersA[index + 1] === header ? index : headersA.indexOf(header) - 1;
        const cellA = cellsA[oldIndex];
        const a = comparisonValue(cellA), b = comparisonValue(cellB);
        if (a === null || b === null || a === b) return;
        const ordinal = /^(assente|bassa|media|alta)$/i.test(cellB.textContent.trim());
        const rowSign = header === "Numero ricevute" && cellsB[1]?.textContent.trim() === "−" ? "negativo" : "";
        playerComparisonDelta(cellB, b - a, lowerComparisonIsBetter(header, `${context} ${rowSign}`), ordinal);
      });
    });
  }

  function getTableDataRows(table) {
    const rows = Array.from(table.querySelectorAll("tbody tr, tfoot tr"));
    return rows.map((row) => Array.from(row.querySelectorAll("td")));
  }

  function parseCellValue(cell) {
    if (!cell) {
      return null;
    }
    if (cell.dataset && cell.dataset.rank) {
      const rank = Number(cell.dataset.rank);
      return Number.isFinite(rank) ? rank : null;
    }
    const text = cell.textContent;
    if (!text) {
      return null;
    }
    const cleaned = text.trim().replace(",", ".");
    if (cleaned === "—") {
      return null;
    }
    if (cleaned.endsWith("%")) {
      const num = Number.parseFloat(cleaned.slice(0, -1));
      return Number.isFinite(num) ? num / 100 : null;
    }
    const value = Number.parseFloat(cleaned.replace(/[^0-9.-]/g, ""));
    return Number.isFinite(value) ? value : null;
  }

  function markDiffCell(cell, delta) {
    if (!Number.isFinite(delta) || delta === 0) {
      return;
    }
    const arrow = document.createElement("span");
    arrow.className = delta > 0 ? "diff-arrow diff-up" : "diff-arrow diff-down";
    arrow.textContent = delta > 0 ? "▲" : "▼";
    cell.appendChild(arrow);
  }

  function renderMatrixSection(title, description, names, matrix, rowTotals, colTotals, totalLabel, colorConfig, includeTotalsRow, totalsRowLabel = "Totali") {
    const section = document.createElement("div");
    const heading = document.createElement("h2");
    heading.textContent = title;
    const note = document.createElement("p");
    note.className = "note";
    note.textContent = description;
    section.appendChild(heading);
    section.appendChild(note);

    const table = document.createElement("table");
    table.className = "matrix-table";
    const thead = document.createElement("thead");
    const headerRow = document.createElement("tr");

    const firstTh = document.createElement("th");
    firstTh.innerHTML = "Chi viene scelto →<br>Chi sceglie ↓";
    headerRow.appendChild(firstTh);

    names.forEach((name) => {
      const th = document.createElement("th");
      setHeaderText(th, name);
      headerRow.appendChild(th);
    });

    const totalTh = document.createElement("th");
    setHeaderText(totalTh, totalLabel);
    totalTh.classList.add("sticky-right");
    headerRow.appendChild(totalTh);

    thead.appendChild(headerRow);
    table.appendChild(thead);

    const tbody = document.createElement("tbody");
    const minMax = getMinMaxConfig(matrix, rowTotals, colTotals, colorConfig);
    matrix.forEach((row, i) => {
      const tr = document.createElement("tr");
      const rowHeader = document.createElement("th");
      rowHeader.textContent = names[i];
      tr.appendChild(rowHeader);

      row.forEach((cell) => {
        const td = document.createElement("td");
        td.textContent = cell;
        if (colorConfig?.matrix) {
          const range = minMax.matrix;
          applyHeatmap(td, cell, range.min, range.max, colorConfig.matrix.palette);
        }
        tr.appendChild(td);
      });

      const total = document.createElement("td");
      total.textContent = rowTotals[i];
      total.classList.add("sticky-right");
      if (colorConfig?.totals) {
        const range = minMax.totals;
        applyHeatmap(total, rowTotals[i], range.min, range.max, colorConfig.totals.palette);
      }
      tr.appendChild(total);

      tbody.appendChild(tr);
    });
    table.appendChild(tbody);

    if (includeTotalsRow && colTotals) {
      const tfoot = document.createElement("tfoot");
      const tr = document.createElement("tr");
      const label = document.createElement("th");
      label.textContent = totalsRowLabel;
      tr.appendChild(label);

      colTotals.forEach((value) => {
        const td = document.createElement("td");
        td.textContent = value;
        if (colorConfig?.totals) {
          const range = minMax.totals;
          applyHeatmap(td, value, range.min, range.max, colorConfig.totals.palette);
        }
        tr.appendChild(td);
      });

      const total = document.createElement("td");
      total.textContent = colTotals.reduce((acc, value) => acc + value, 0);
      total.classList.add("sticky-right");
      tr.appendChild(total);

      tfoot.appendChild(tr);
      table.appendChild(tfoot);
    }

    const wrapper = document.createElement("div");
    wrapper.className = "table-wrap";
    wrapper.appendChild(table);
    section.appendChild(wrapper);

    return section;
  }

  function renderReciprociSection(title, description, names, matrix, colorConfig) {
    const section = document.createElement("div");
    const heading = document.createElement("h2");
    heading.textContent = title;
    const note = document.createElement("p");
    note.className = "note";
    note.textContent = description;
    section.appendChild(heading);
    section.appendChild(note);

    const table = document.createElement("table");
    table.className = "matrix-table";
    const thead = document.createElement("thead");
    const headerRow = document.createElement("tr");
    const firstTh = document.createElement("th");
    firstTh.innerHTML = "Chi viene scelto →<br>Chi sceglie ↓";
    headerRow.appendChild(firstTh);

    names.forEach((name) => {
      const th = document.createElement("th");
      setHeaderText(th, name);
      headerRow.appendChild(th);
    });

    const totalTh = document.createElement("th");
    setHeaderText(totalTh, "Totale reciprocità");
    totalTh.classList.add("sticky-right");
    headerRow.appendChild(totalTh);

    const idxTh = document.createElement("th");
    setHeaderText(idxTh, "Indice reciprocità");
    headerRow.appendChild(idxTh);

    thead.appendChild(headerRow);
    table.appendChild(thead);

    const tbody = document.createElement("tbody");
    const rowTotals = sumRows(matrix);
    const colTotals = sumColumns(matrix);
    const reciprocalIndex = rowTotals.map((total, idx) => {
      const denom = matrix.length - 1;
      return denom > 0 ? total / denom : 0;
    });

    const minMax = getMinMaxConfig(matrix, rowTotals, colTotals, colorConfig);
    matrix.forEach((row, i) => {
      const tr = document.createElement("tr");
      const rowHeader = document.createElement("th");
      rowHeader.textContent = names[i];
      tr.appendChild(rowHeader);

      row.forEach((cell) => {
        const td = document.createElement("td");
        td.textContent = cell;
        if (colorConfig?.matrix) {
          const range = minMax.matrix;
          applyHeatmap(td, cell, range.min, range.max, colorConfig.matrix.palette);
        }
        tr.appendChild(td);
      });

      const total = document.createElement("td");
      total.textContent = rowTotals[i];
      total.classList.add("sticky-right");
      if (colorConfig?.totals) {
        const range = minMax.totals;
        applyHeatmap(total, rowTotals[i], range.min, range.max, colorConfig.totals.palette);
      }
      tr.appendChild(total);

      const idxCell = document.createElement("td");
      idxCell.textContent = formatPercent(reciprocalIndex[i]);
      tr.appendChild(idxCell);

      tbody.appendChild(tr);
    });

    table.appendChild(tbody);

    const tfoot = document.createElement("tfoot");
    const tr = document.createElement("tr");
    const label = document.createElement("th");
    label.textContent = "Totali";
    tr.appendChild(label);

    colTotals.forEach((value) => {
      const td = document.createElement("td");
      td.textContent = value;
      if (colorConfig?.totals) {
        const range = minMax.totals;
        applyHeatmap(td, value, range.min, range.max, colorConfig.totals.palette);
      }
      tr.appendChild(td);
    });

    const totalSum = rowTotals.reduce((acc, value) => acc + value, 0);
    const totalCell = document.createElement("td");
    totalCell.textContent = totalSum;
    totalCell.classList.add("sticky-right");
    tr.appendChild(totalCell);

    const avgIdx = reciprocalIndex.reduce((acc, value) => acc + value, 0) / reciprocalIndex.length;
    const avgCell = document.createElement("td");
    avgCell.textContent = formatPercent(avgIdx);
    tr.appendChild(avgCell);

    tfoot.appendChild(tr);
    table.appendChild(tfoot);

    const wrapper = document.createElement("div");
    wrapper.className = "table-wrap";
    wrapper.appendChild(table);
    section.appendChild(wrapper);

    return section;
  }

  function setHeaderText(cell, text) {
    const value = text == null ? "" : String(text);
    const words = value.trim().split(/\s+/).filter(Boolean);
    cell.textContent = "";
    if (words.length <= 1) {
      cell.textContent = value;
      return;
    }
    const lines = [];
    words.forEach((word) => {
      if (!lines.length) {
        lines.push(word);
        return;
      }
      if (word.length <= 1) {
        lines[lines.length - 1] = `${lines[lines.length - 1]} ${word}`;
        return;
      }
      lines.push(word);
    });
    lines.forEach((line) => {
      const span = document.createElement("span");
      span.textContent = line;
      span.style.display = "block";
      cell.appendChild(span);
    });
  }

  async function buildStaticHtml(dataset) {
    const baseHtml = document.documentElement.outerHTML;
    const [styles, appJs] = await Promise.all([
      getAssetText("styles.css", ".css", "Seleziona styles.css"),
      getAssetText("app.js", ".js", "Seleziona app.js")
    ]);

    const exportedDatasets = datasets.length ? datasets : [dataset];
    const state = {
      currentDatasetId,
      compareA: compareSelectA?.value || null,
      compareB: compareSelectB?.value || null
    };
    const activeView = getActiveView() || restoreView() || "responses";
    const baseOrder = [
      state.compareA,
      state.compareB,
      ...exportedDatasets.map((entry) => entry.id)
    ].filter(Boolean);
    const exportOrder = Array.from(new Set(baseOrder));

    const datasetsJson = escapeScriptTag(JSON.stringify(exportedDatasets.map((entry) => ({
      id: entry.id,
      name: entry.name,
      csv: entry.csv
    }))));
    const exportOrderJson = escapeScriptTag(JSON.stringify(exportOrder));
    const stateJson = escapeScriptTag(JSON.stringify(state));
    const viewJson = escapeScriptTag(JSON.stringify(activeView));

    const preload = `
      window.TEAMWEAVE_DISABLE_SW = true;
      window.TEAMWEAVE_EXPORT_MODE = true;
      window.TEAMWEAVE_EXPORT_ORDER = ${exportOrderJson};
      (function() {
        const datasets = ${datasetsJson};
        const state = ${stateJson};
        const view = ${viewJson};
        localStorage.setItem(${JSON.stringify(DATASETS_KEY)}, JSON.stringify(datasets));
        localStorage.setItem(${JSON.stringify(DATASET_STATE_KEY)}, JSON.stringify(state));
        localStorage.setItem(${JSON.stringify(VIEW_KEY)}, view);
      })();
    `;

    const safeAppJs = escapeScriptTag(appJs);
    const inlineScript = `<script>${preload}\n${safeAppJs}</script>`;
    const inlineStyles = `<style>\n${styles}\n</style>`;

    const manifestPattern = new RegExp("<link[^>]*manifest\\.json[^>]*>", "i");
    const stylesPattern = new RegExp("<link[^>]*styles\\.css[^>]*>", "i");
    const scriptPattern = new RegExp("<script[^>]*app\\.js[^>]*><" + "/script>", "i");

    let html = `<!doctype html>\n${baseHtml}`
      .replace(manifestPattern, "")
      .replace(stylesPattern, inlineStyles)
      .replace(scriptPattern, inlineScript);

    if (!html.includes(inlineScript)) {
      html = html.replace("</body>", `${inlineScript}\n</body>`);
    }
    if (!html.includes(inlineStyles)) {
      html = html.replace("</head>", `${inlineStyles}\n</head>`);
    }

    return html;
  }

  async function getAssetText(url, accept, label) {
    try {
      const response = await fetch(url, { cache: "no-store" });
      if (response.ok) {
        return await response.text();
      }
    } catch (error) {
      // Fallback to inline content for blocked fetch.
    }
    if (url.endsWith("styles.css") && INLINE_STYLES !== "__INLINE_STYLES__") {
      return INLINE_STYLES;
    }
    if (url.endsWith("app.js") && INLINE_APP !== "__INLINE_APP__") {
      return INLINE_APP;
    }
    throw new Error(`Impossibile recuperare: ${label}`);
  }

  function escapeScriptTag(value) {
    const pattern = new RegExp("<" + "/script", "gi");
    return String(value || "").replace(pattern, "<\\/script");
  }

  function escapeHtml(value) {
    return String(value || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function renderSummarySection(analysis) {
    const section = document.createElement("div");
    const heading = document.createElement("h2");
    heading.textContent = "Dati riassuntivi";
    section.appendChild(heading);

    const note = document.createElement("p");
    note.className = "note";
    note.textContent = "Indicatori principali per atleta + classificazione automatica.";
    section.appendChild(note);

    const table = document.createElement("table");
    table.className = "matrix-table";

    const thead = document.createElement("thead");
    const row1 = document.createElement("tr");
    [
      "Atleta",
      "Scelte ricevute + (Tecniche)",
      "Scelte ricevute + (Attitudinali)",
      "Scelte ricevute + (Sociali)",
      "Scelte ricevute + (Totali)",
      "Scelte ricevute - (Tecniche)",
      "Scelte ricevute - (Attitudinali)",
      "Scelte ricevute - (Sociali)",
      "Scelte ricevute - (Totali)",
      "Scelte date +",
      "Scelte date -",
      "Reciproci +",
      "Reciproci -",
      "Forza legami",
      "Forza antagonismo",
      "Positive date e non ricambiate",
      "Positive ricevute e non ricambiate"
    ].forEach((label) => {
      const th = document.createElement("th");
      setHeaderText(th, label);
      row1.appendChild(th);
    });
    thead.appendChild(row1);
    table.appendChild(thead);

    const tbody = document.createElement("tbody");
    analysis.summaryRows.forEach((row) => {
      const tr = document.createElement("tr");
      const cells = [
        row.name,
        row.positiveReceived.Tecniche,
        row.positiveReceived.Attitudinali,
        row.positiveReceived.Sociali,
        row.positiveReceived.Totali,
        row.negativeReceived.Tecniche,
        row.negativeReceived.Attitudinali,
        row.negativeReceived.Sociali,
        row.negativeReceived.Totali,
        row.positiveGiven,
        row.negativeGiven,
        row.reciprociPos,
        row.reciprociNeg,
        row.forzaLegami,
        row.forzaAntagonismo,
        row.nonRicambiateDate,
        row.nonRicambiateRicevute
      ];

      cells.forEach((value, index) => {
        const cell = index === 0 ? document.createElement("th") : document.createElement("td");
        cell.textContent = value;
        tr.appendChild(cell);
      });
      tbody.appendChild(tr);
    });
    table.appendChild(tbody);

    const tfoot = document.createElement("tfoot");
    const tr = document.createElement("tr");
    const averageLabel = document.createElement("th");
    averageLabel.textContent = "Media di squadra";
    tr.appendChild(averageLabel);

    const avgCells = [
      analysis.averages.positiveReceivedTecniche,
      analysis.averages.positiveReceivedAttitudinali,
      analysis.averages.positiveReceivedSociali,
      analysis.averages.positiveReceivedTotal,
      analysis.averages.negativeReceivedTecniche,
      analysis.averages.negativeReceivedAttitudinali,
      analysis.averages.negativeReceivedSociali,
      analysis.averages.negativeReceivedTotal,
      analysis.averages.positiveGiven,
      analysis.averages.negativeGiven,
      analysis.averages.reciprociPos,
      analysis.averages.reciprociNeg,
      analysis.averages.forzaLegami,
      analysis.averages.forzaAntagonismo,
      analysis.averages.nonRicambiateDate,
      analysis.averages.nonRicambiateRicevute
    ];

    avgCells.forEach((value) => {
      const td = document.createElement("td");
      td.textContent = formatNumber(value);
      tr.appendChild(td);
    });

    tfoot.appendChild(tr);
    table.appendChild(tfoot);

    const wrapper = document.createElement("div");
    wrapper.className = "table-wrap";
    wrapper.appendChild(table);
    section.appendChild(wrapper);

    applySummaryColors(table, analysis);

    const classHeading = document.createElement("h3");
    classHeading.textContent = "Classificazione";
    classHeading.style.marginTop = "2rem";
    section.appendChild(classHeading);

    const classNote = document.createElement("p");
    classNote.className = "note";
    classNote.textContent = "Le influenze per categoria sono confrontate con la rispettiva media di squadra: alta dalla media in su, media da metà media, bassa sotto metà media. Assente indica che non ci sono scelte di quel segno nella categoria. Le etichette descrivono le percezioni espresse nelle risposte; l’ambito attitudinale comprende anche fiducia e leadership, oltre all’impegno.";
    section.appendChild(classNote);

    const classTable = document.createElement("table");
    classTable.className = "matrix-table";
    const classHead = document.createElement("thead");
    const classRow = document.createElement("tr");
    [
      "Atleta", "Influenza positiva (Totale)", "Influenza negativa (Totale)",
      ...CATEGORIES.flatMap((category) => [`Influenza positiva (${category})`, `Influenza negativa (${category})`]),
      "Equilibrio relazionale", "Etichetta sintetica"
    ].forEach((label) => {
      const th = document.createElement("th");
      setHeaderText(th, label);
      classRow.appendChild(th);
    });
    classHead.appendChild(classRow);
    classTable.appendChild(classHead);

    const classBody = document.createElement("tbody");
    const influenceRank = { Bassa: 1, Media: 2, Alta: 3 };
    const equilibrioRank = { Ignorata: 1, Bilanciata: 2, Selettiva: 3 };
    analysis.classifications.forEach((row) => {
      const tr = document.createElement("tr");
      const cells = [
        { value: row.name },
        { value: row.inflPos, mode: "positive" },
        { value: row.inflNeg, mode: "negative" },
        ...CATEGORIES.flatMap((category) => [
          { value: row.byCategory[category].inflPos, mode: "positive" },
          { value: row.byCategory[category].inflNeg, mode: "negative" }
        ]),
        { value: row.equilibrio, mode: "balance" },
        { value: row.label, mode: "label" }
      ];
      cells.forEach(({ value, mode }, idx) => {
        const cell = idx === 0 ? document.createElement("th") : document.createElement("td");
        cell.textContent = value;
        if (mode === "positive" || mode === "negative") {
          applyLabelFill(cell, value, mode);
          cell.dataset.rank = influenceRank[value] || 0;
        } else if (mode === "balance") {
          applyEquilibrioFill(cell, value);
          cell.dataset.rank = equilibrioRank[value] || 0;
        } else if (mode === "label") {
          cell.classList.add("classification-label");
        }
        tr.appendChild(cell);
      });
      classBody.appendChild(tr);
    });
    classTable.appendChild(classBody);

    const classWrap = document.createElement("div");
    classWrap.className = "table-wrap classification-wrap";
    classWrap.appendChild(classTable);
    section.appendChild(classWrap);

    return section;
  }

  function renderCompareSection() {
    const section = document.createElement("div");
    const heading = document.createElement("h2");
    heading.textContent = "Confronto test";
    section.appendChild(heading);

    const note = document.createElement("p");
    note.className = "note";
    note.textContent = "Le differenze sono calcolate come B - A.";
    section.appendChild(note);

    if (datasets.length < 2) {
      const empty = document.createElement("p");
      empty.textContent = "Carica almeno due dataset per vedere il confronto.";
      section.appendChild(empty);
      return section;
    }

    const datasetA = datasets.find((dataset) => dataset.id === compareSelectA.value);
    const datasetB = datasets.find((dataset) => dataset.id === compareSelectB.value);
    if (!datasetA || !datasetB) {
      const empty = document.createElement("p");
      empty.textContent = "Seleziona due dataset validi.";
      section.appendChild(empty);
      return section;
    }

    const title = document.createElement("p");
    title.className = "note";
    title.textContent = `A: ${datasetA.name} | B: ${datasetB.name}`;
    section.appendChild(title);

    const summaryTable = document.createElement("table");
    summaryTable.className = "matrix-table";
    const summaryHead = document.createElement("thead");
    const summaryRow = document.createElement("tr");
    ["Metrica", "A", "B", "Delta"].forEach((label) => {
      const th = document.createElement("th");
      setHeaderText(th, label);
      summaryRow.appendChild(th);
    });
    summaryHead.appendChild(summaryRow);
    summaryTable.appendChild(summaryHead);

    const summaryBody = document.createElement("tbody");
    const summaryMetrics = [
      {
        label: "Risposte",
        get: (analysis) => analysis.rows.length,
        polarity: "neutral"
      },
      {
        label: "Atlete",
        get: (analysis) => analysis.names.length,
        polarity: "neutral"
      },
      {
        label: "Indice reciprocita +",
        get: (analysis) => computeReciprocityIndex(analysis.matrices.reciprociPos),
        polarity: "higher"
      },
      {
        label: "Indice reciprocita -",
        get: (analysis) => computeReciprocityIndex(analysis.matrices.reciprociNeg),
        polarity: "lower"
      }
    ];

    summaryMetrics.forEach((metric) => {
      const tr = document.createElement("tr");
      const label = document.createElement("th");
      label.textContent = metric.label;
      tr.appendChild(label);
      const aValue = metric.get(datasetA.analysis);
      const bValue = metric.get(datasetB.analysis);
      const delta = Number(bValue) - Number(aValue);
      const cells = [formatCompareValue(aValue), formatCompareValue(bValue), formatCompareDelta(delta, metric.label)];
      cells.forEach((value, idx) => {
        const td = document.createElement("td");
        td.textContent = value;
        if (idx === 2) {
          applyDeltaClass(td, delta, metric.polarity);
        }
        tr.appendChild(td);
      });
      summaryBody.appendChild(tr);
    });
    summaryTable.appendChild(summaryBody);

    const summaryWrap = document.createElement("div");
    summaryWrap.className = "table-wrap";
    summaryWrap.appendChild(summaryTable);
    section.appendChild(summaryWrap);

    const detailHeading = document.createElement("h3");
    detailHeading.textContent = "Differenze per atleta";
    detailHeading.style.marginTop = "2rem";
    section.appendChild(detailHeading);

    const compareTable = document.createElement("table");
    compareTable.className = "matrix-table";
    const head = document.createElement("thead");
    const headerRow = document.createElement("tr");
    [
      "Atleta",
      "Delta scelte ricevute + (Totali)",
      "Delta scelte ricevute - (Totali)",
      "Delta reciproci +",
      "Delta reciproci -",
      "Delta positive ricevute non ricambiate",
      "Delta positive date non ricambiate"
    ].forEach((label) => {
      const th = document.createElement("th");
      setHeaderText(th, label);
      headerRow.appendChild(th);
    });
    head.appendChild(headerRow);
    compareTable.appendChild(head);

    const body = document.createElement("tbody");
    const mapA = buildSummaryMap(datasetA.analysis.summaryRows);
    const mapB = buildSummaryMap(datasetB.analysis.summaryRows);
    const allNames = Array.from(
      new Set([...datasetA.analysis.names, ...datasetB.analysis.names].map((name) => normalizeName(name)))
    );
    const nameLookup = new Map();
    datasetA.analysis.names.forEach((name) => nameLookup.set(normalizeName(name), name));
    datasetB.analysis.names.forEach((name) => {
      if (!nameLookup.has(normalizeName(name))) {
        nameLookup.set(normalizeName(name), name);
      }
    });
    allNames.forEach((key) => {
      const rowA = mapA.get(key);
      const rowB = mapB.get(key);
      const tr = document.createElement("tr");
      const nameCell = document.createElement("th");
      nameCell.textContent = nameLookup.get(key) || key;
      tr.appendChild(nameCell);
      const metrics = [
        { value: diffValue(rowA?.positiveReceived?.Totali, rowB?.positiveReceived?.Totali), polarity: "higher" },
        { value: diffValue(rowA?.negativeReceived?.Totali, rowB?.negativeReceived?.Totali), polarity: "lower" },
        { value: diffValue(rowA?.reciprociPos, rowB?.reciprociPos), polarity: "higher" },
        { value: diffValue(rowA?.reciprociNeg, rowB?.reciprociNeg), polarity: "lower" },
        { value: diffValue(rowA?.nonRicambiateRicevute, rowB?.nonRicambiateRicevute), polarity: "lower" },
        { value: diffValue(rowA?.nonRicambiateDate, rowB?.nonRicambiateDate), polarity: "lower" }
      ];
      metrics.forEach((metric) => {
        const td = document.createElement("td");
        td.textContent = formatCompareDelta(metric.value);
        applyDeltaClass(td, metric.value, metric.polarity);
        tr.appendChild(td);
      });
      body.appendChild(tr);
    });
    compareTable.appendChild(body);

    const compareWrap = document.createElement("div");
    compareWrap.className = "table-wrap";
    compareWrap.appendChild(compareTable);
    section.appendChild(compareWrap);

    return section;
  }

  function buildSummaryMap(rows) {
    const map = new Map();
    rows.forEach((row) => {
      map.set(normalizeName(row.name), row);
    });
    return map;
  }

  function diffValue(valueA, valueB) {
    if (!Number.isFinite(valueA) || !Number.isFinite(valueB)) {
      return null;
    }
    return valueB - valueA;
  }

  function formatCompareValue(value) {
    if (!Number.isFinite(value)) {
      return "—";
    }
    if (value % 1 !== 0 && value <= 1) {
      return formatPercent(value);
    }
    return formatNumber(value);
  }

  function formatCompareDelta(value, label) {
    if (!Number.isFinite(value)) {
      return "—";
    }
    const sign = value > 0 ? "+" : "";
    if (label && label.includes("Indice")) {
      return `${sign}${formatPercent(value)}`;
    }
    return `${sign}${formatNumber(value)}`;
  }

  function applyDeltaClass(cell, value, polarity) {
    if (!Number.isFinite(value) || value === 0 || polarity === "neutral") {
      return;
    }
    const isPositive = value > 0;
    if (polarity === "higher") {
      cell.classList.add(isPositive ? "delta-good" : "delta-bad");
      return;
    }
    if (polarity === "lower") {
      cell.classList.add(isPositive ? "delta-bad" : "delta-good");
    }
  }

  function analyzeCaptainPairs(analysis) {
    const positive = buildReciprociMatrix(analysis.matrices.leadershipPos);
    const influenceRanks = { Assente: 0, Bassa: 1, Media: 2, Alta: 3 };
    const profiles = analysis.classifications.map((row) => ({
      attitude: influenceRanks[row.byCategory.Attitudinali.inflPos] || 0,
      social: influenceRanks[row.byCategory.Sociali.inflPos] || 0
    }));
    const pairs = [];
    for (let first = 0; first < analysis.names.length; first += 1) {
      for (let second = first + 1; second < analysis.names.length; second += 1) {
        const onlyFirst = [], onlySecond = [], shared = [], uncovered = [];
        analysis.names.forEach((name, index) => {
          if (index === first || index === second) return;
          const fromFirst = positive[first][index] > 0;
          const fromSecond = positive[second][index] > 0;
          if (fromFirst && fromSecond) shared.push(index);
          else if (fromFirst) onlyFirst.push(index);
          else if (fromSecond) onlySecond.push(index);
          else uncovered.push(index);
        });
        const covered = onlyFirst.length + onlySecond.length + shared.length;
        pairs.push({
          first, second, onlyFirst, onlySecond, shared, uncovered, covered,
          totalPeers: Math.max(0, analysis.names.length - 2),
          degreeFirst: onlyFirst.length + shared.length, degreeSecond: onlySecond.length + shared.length,
          attitudeFloor: Math.min(profiles[first].attitude, profiles[second].attitude),
          socialFloor: Math.min(profiles[first].social, profiles[second].social),
          profileSum: profiles[first].attitude + profiles[second].attitude + profiles[first].social + profiles[second].social,
        });
      }
    }
    return pairs;
  }

  function rankCaptainPairs(pairs) {
    return [...pairs].sort((a, b) => b.attitudeFloor - a.attitudeFloor
      || b.socialFloor - a.socialFloor
      || b.profileSum - a.profileSum
      || b.covered - a.covered);
  }

  function renderCaptainPairSection(analysis) {
    const section = document.createElement("div");
    section.className = "captain-section";
    const addText = (parent, tag, text, className) => {
      const element = document.createElement(tag);
      element.textContent = text;
      if (className) element.className = className;
      parent.appendChild(element);
      return element;
    };
    addText(section, "h2", "Capitano e vicecapitano");
    addText(section, "p", "Prima il profilo positivo attitudinale e sociale di entrambe le candidate, poi la copertura delle compagne attraverso reciproci positivi. Le scelte tecniche sono escluse da questa analisi.", "note");
    const pairs = analyzeCaptainPairs(analysis);
    if (!pairs.length) {
      addText(section, "p", "Servono almeno due giocatrici per confrontare le coppie.", "note");
      return section;
    }
    const controls = document.createElement("div");
    controls.className = "captain-controls";
    section.appendChild(controls);
    const makeSelect = (label, options) => {
      const control = document.createElement("label");
      control.className = "player-control";
      control.appendChild(document.createTextNode(label));
      const select = document.createElement("select");
      options.forEach(([value, text]) => select.add(new Option(text, value)));
      control.appendChild(select);
      controls.appendChild(control);
      return select;
    };
    const options = analysis.names.map((name, index) => [String(index), name]);
    const captain = makeSelect("Capitano", options);
    const deputy = makeSelect("Vicecapitano", options);
    const best = rankCaptainPairs(pairs)[0];
    captain.value = String(best.first);
    deputy.value = String(best.second);
    const swap = document.createElement("button");
    swap.type = "button";
    swap.textContent = "Inverti i ruoli";
    controls.appendChild(swap);
    addText(section, "p", "Copertura: altre compagne raggiunte almeno da una candidata, senza duplicati. Si usano solo i reciproci sociali e attitudinali; il rapporto tra capitano e vice non conta nella copertura né come criterio di scelta.", "note");
    addText(section, "p", "Primo criterio: si confronta il livello positivo attitudinale più basso della coppia, poi quello sociale più basso, infine la somma dei quattro livelli (Assente = 0, Bassa = 1, Media = 2, Alta = 3). Così una candidata forte non compensa un livello debole dell’altra. Secondo criterio, a parità di profilo: copertura senza duplicati. A parità di profilo e copertura le coppie sono equivalenti, senza altri criteri di spareggio. I ruoli restano a tua scelta e non modificano il punteggio.", "note");
    const recommendation = addText(section, "p", "", "captain-recommendation");
    const detail = document.createElement("div");
    section.appendChild(detail);
    addText(section, "h3", "Classifica delle coppie");
    const ranking = document.createElement("div");
    section.appendChild(ranking);
    const renderDetail = () => {
      const first = Number(captain.value), second = Number(deputy.value);
      Array.from(captain.options).forEach((option) => { option.disabled = Number(option.value) === second; });
      Array.from(deputy.options).forEach((option) => { option.disabled = Number(option.value) === first; });
      const pair = pairs.find((item) => item.first === Math.min(first, second) && item.second === Math.max(first, second));
      detail.replaceChildren();
      if (!pair) return;
      addText(detail, "h3", `${analysis.names[first]} · ${analysis.names[second]}`);
      const stats = document.createElement("div");
      stats.className = "player-stats";
      [
        ["Minimo attitudinale +", ["Assente", "Bassa", "Media", "Alta"][pair.attitudeFloor]],
        ["Minimo sociale +", ["Assente", "Bassa", "Media", "Alta"][pair.socialFloor]],
        ["Compagne coperte", `${pair.covered} / ${pair.totalPeers}`],
        ["Copertura", pair.totalPeers ? formatPercent(pair.covered / pair.totalPeers) : "Non applicabile"],
        ["Compagne in comune", pair.shared.length],
        ["Compagne non coperte", pair.uncovered.length]
      ].forEach(([label, value]) => {
        const card = document.createElement("div");
        addText(card, "span", label);
        addText(card, "strong", String(value));
        stats.appendChild(card);
      });
      detail.appendChild(stats);
      const onlyCaptain = first === pair.first ? pair.onlyFirst : pair.onlySecond;
      const onlyDeputy = first === pair.first ? pair.onlySecond : pair.onlyFirst;
      const groups = [
        [`Solo ${analysis.names[first]}`, onlyCaptain, "captain-only"],
        [`Entrambe`, pair.shared, "captain-shared"],
        [`Solo ${analysis.names[second]}`, onlyDeputy, "deputy-only"],
        ["Non coperte", pair.uncovered, "captain-uncovered"]
      ];
      addText(detail, "h4", "Come si distribuisce la copertura");
      const chart = document.createElement("div");
      chart.className = "captain-coverage";
      chart.setAttribute("role", "img");
      chart.setAttribute("aria-label", groups.map(([label, members]) => `${label}: ${members.length}`).join("; "));
      groups.forEach(([label, members, className]) => {
        if (!members.length) return;
        const segment = document.createElement("div");
        segment.className = className;
        segment.style.flexGrow = members.length;
        segment.title = `${label}: ${members.length}`;
        segment.textContent = String(members.length);
        chart.appendChild(segment);
      });
      if (pair.totalPeers) detail.appendChild(chart);
      else addText(detail, "p", "Non ci sono altre compagne su cui calcolare la copertura.", "note");
      const groupList = document.createElement("div");
      groupList.className = "captain-groups";
      groups.forEach(([label, members, className]) => {
        const card = document.createElement("div");
        card.className = className;
        addText(card, "h4", `${label} (${members.length})`);
        addText(card, "p", members.map((index) => analysis.names[index]).join(", ") || "Nessuna");
        groupList.appendChild(card);
      });
      detail.appendChild(groupList);
      addText(detail, "h4", "Indicatori per assegnare i ruoli");
      detail.appendChild(renderPlayerTable(
        ["Giocatrice", "Ruolo scelto", "Influenza attitudinale +", "Influenza sociale +", "Altre compagne coperte", "Attitudinali ricevute +", "Attitudinali ricevute −", "Sociali ricevute +", "Sociali ricevute −", "Profilo attitudinale"],
        [first, second].map((index, position) => {
          const row = analysis.summaryRows[index];
          return [analysis.names[index], position ? "Vicecapitano" : "Capitano", analysis.classifications[index].byCategory.Attitudinali.inflPos, analysis.classifications[index].byCategory.Sociali.inflPos, index === pair.first ? pair.degreeFirst : pair.degreeSecond, row.positiveReceived.Attitudinali, row.negativeReceived.Attitudinali, row.positiveReceived.Sociali, row.negativeReceived.Sociali, analysis.classifications[index].byCategory.Attitudinali.label];
        })
      ));
      Array.from(ranking.querySelectorAll("tbody tr")).forEach((row) => {
        const active = row.dataset.pair === `${pair.first}-${pair.second}`;
        row.classList.toggle("captain-selected", active);
        row.querySelector("button")?.setAttribute("aria-pressed", String(active));
      });
    };
    const renderRanking = () => {
      const ordered = rankCaptainPairs(pairs);
      const top = ordered[0];
      const tied = ordered.filter((pair) => pair.attitudeFloor === top.attitudeFloor
        && pair.socialFloor === top.socialFloor && pair.profileSum === top.profileSum && pair.covered === top.covered).length;
      recommendation.textContent = `${tied === 1 ? "Migliore coppia" : "Una delle migliori coppie"} per profilo attitudinale e sociale, poi copertura: ${analysis.names[top.first]} e ${analysis.names[top.second]}. Copre ${top.covered} su ${top.totalPeers} compagne.`;
      if (tied > 1) recommendation.textContent += ` ${tied} coppie sono a pari merito.`;
      if (!ordered.some((pair) => pair.attitudeFloor >= 2 && pair.socialFloor >= 2)) {
        recommendation.textContent += " Nessuna coppia ha entrambe le influenze positive almeno medie per tutte e due le candidate: verifica i profili prima della scelta.";
      }
      if (!ordered.some((pair) => pair.covered > 0)) {
        recommendation.textContent += " Nessuna coppia copre altre compagne con reciproci sociali o attitudinali: la copertura non distingue le coppie.";
      }
      const table = renderPlayerTable(
        ["Coppia", "Minimo attitudinale +", "Minimo sociale +", "Somma livelli +", "Compagne coperte", "Copertura", "Coperte dalla prima", "Coperte dalla seconda", "In comune", "Dettaglio"],
        ordered.map((pair) => [
          `${analysis.names[pair.first]} + ${analysis.names[pair.second]}`,
          ["Assente", "Bassa", "Media", "Alta"][pair.attitudeFloor],
          ["Assente", "Bassa", "Media", "Alta"][pair.socialFloor], pair.profileSum,
          `${pair.covered} / ${pair.totalPeers}`, pair.totalPeers ? formatPercent(pair.covered / pair.totalPeers) : "—",
          pair.degreeFirst, pair.degreeSecond, pair.shared.length, ""
        ])
      );
      table.classList.add("captain-ranking");
      table.querySelectorAll("tbody tr").forEach((row, index) => {
        const pair = ordered[index];
        row.dataset.pair = `${pair.first}-${pair.second}`;
        const button = document.createElement("button");
        button.type = "button";
        button.textContent = "Esamina";
        button.setAttribute("aria-label", `Esamina ${analysis.names[pair.first]} e ${analysis.names[pair.second]}`);
        button.addEventListener("click", () => {
          captain.value = String(pair.first);
          deputy.value = String(pair.second);
          renderDetail();
        });
        row.lastElementChild.appendChild(button);
      });
      ranking.replaceChildren(table);
      renderDetail();
    };
    captain.addEventListener("change", renderDetail);
    deputy.addEventListener("change", renderDetail);
    swap.addEventListener("click", () => {
      const previous = captain.value;
      captain.value = deputy.value;
      deputy.value = previous;
      renderDetail();
    });
    renderRanking();
    return section;
  }

  function analyzeCouncil(analysis, members) {
    const unique = [...new Set(members)].filter((index) => Number.isInteger(index) && index >= 0 && index < analysis.names.length);
    const selected = new Set(unique);
    const ranks = { Assente: 0, Bassa: 1, Media: 2, Alta: 3 };
    const matrix = analysis.matrices.leadershipPos;
    const peers = analysis.names.flatMap((name, index) => selected.has(index) ? [] : [{
      index,
      reachedBy: unique.filter((member) => matrix[member][index] > 0 && matrix[index][member] > 0)
    }]);
    const attitudes = unique.map((index) => ranks[analysis.classifications[index].byCategory.Attitudinali.inflPos] || 0);
    const socials = unique.map((index) => ranks[analysis.classifications[index].byCategory.Sociali.inflPos] || 0);
    return {
      members: unique, peers,
      covered: peers.filter((peer) => peer.reachedBy.length > 0).length,
      totalPeers: peers.length,
      attitudeFloor: attitudes.length ? Math.min(...attitudes) : 0,
      socialFloor: socials.length ? Math.min(...socials) : 0,
      profileSum: [...attitudes, ...socials].reduce((sum, value) => sum + value, 0)
    };
  }

  function* councilCandidates(analysis, size, fixedCaptain = null) {
    const count = analysis.names.length;
    if (!Number.isInteger(size) || size < 1 || size > count) return;
    if (fixedCaptain !== null && (!Number.isInteger(fixedCaptain) || fixedCaptain < 0 || fixedCaptain >= count)) return;
    const pool = analysis.names.map((_, index) => index).filter((index) => index !== fixedCaptain);
    const selected = fixedCaptain === null ? [] : [fixedCaptain];
    function* visit(start) {
      if (selected.length === size) {
        yield analyzeCouncil(analysis, selected);
        return;
      }
      const remaining = size - selected.length;
      for (let index = start; index <= pool.length - remaining; index += 1) {
        selected.push(pool[index]);
        yield* visit(index + 1);
        selected.pop();
      }
    }
    yield* visit(0);
  }

  function renderCouncilSection(analysis) {
    const section = document.createElement("div");
    section.className = "council-section";
    const add = (parent, tag, text, className) => {
      const element = document.createElement(tag);
      element.textContent = text;
      if (className) element.className = className;
      parent.appendChild(element);
      return element;
    };
    add(section, "h2", "Consiglio della squadra");
    add(section, "p", "Imposta il numero totale di consiglieri, capitano incluso: vengono confrontate le composizioni complete e selezionata la migliore. Puoi applicare un’alternativa o modificare i vice manualmente. Il profilo attitudinale e sociale resta il primo criterio; la copertura delle altre compagne il secondo. Tecnica e rapporti interni al consiglio non entrano nella valutazione.", "note");
    if (!analysis.names.length) {
      add(section, "p", "Non ci sono giocatrici da selezionare.", "note");
      return section;
    }
    const initial = rankCaptainPairs(analyzeCaptainPairs(analysis))[0];
    let captainIndex = initial?.first ?? 0;
    const deputies = new Set(initial ? [initial.second] : []);
    const control = document.createElement("label");
    control.className = "player-control";
    control.appendChild(document.createTextNode("Capitano del consiglio"));
    const captain = document.createElement("select");
    analysis.names.forEach((name, index) => captain.add(new Option(name, index)));
    captain.value = String(captainIndex);
    control.appendChild(captain);
    section.appendChild(control);
    const sizeControl = add(section, "label", "Numero totale di consiglieri (capitano incluso)", "player-control");
    const sizeSelect = document.createElement("select");
    sizeSelect.className = "council-size";
    analysis.names.forEach((_, index) => sizeSelect.add(new Option(`${index + 1} — 1 capitano e ${index} vice`, index + 1)));
    sizeSelect.value = String(Math.min(2, analysis.names.length));
    sizeControl.appendChild(sizeSelect);
    const lockLabel = add(section, "label", "", "council-option");
    const lockCaptain = document.createElement("input");
    lockCaptain.type = "checkbox";
    lockCaptain.checked = true;
    lockLabel.appendChild(lockCaptain);
    add(lockLabel, "span", "Mantieni il capitano selezionato nei consigli suggeriti");
    add(section, "p", "Ordine: profilo attitudinale e sociale di tutti i membri, poi copertura. A parità di questi criteri i consigli sono equivalenti. Cambiando numero o capitano viene applicata la migliore composizione completa.", "note");
    const suggestions = add(section, "div", "", "council-suggestions");
    suggestions.setAttribute("aria-live", "polite");
    const fieldset = document.createElement("fieldset");
    fieldset.className = "council-candidates";
    add(fieldset, "legend", "Vicecapitani — modifica la composizione suggerita");
    const candidates = document.createElement("div");
    candidates.className = "council-options";
    fieldset.appendChild(candidates);
    section.appendChild(fieldset);
    const detail = document.createElement("div");
    detail.setAttribute("aria-live", "polite");
    section.appendChild(detail);
    const render = () => {
      const members = [captainIndex, ...deputies];
      const council = analyzeCouncil(analysis, members);
      candidates.replaceChildren();
      analysis.names.forEach((name, index) => {
        const label = document.createElement("label");
        label.className = "council-option";
        const checkbox = document.createElement("input");
        checkbox.type = "checkbox";
        checkbox.value = String(index);
        checkbox.checked = deputies.has(index);
        checkbox.disabled = index === captainIndex || (!deputies.has(index) && deputies.size >= Number(sizeSelect.value) - 1);
        label.appendChild(checkbox);
        const caption = document.createElement("span");
        add(caption, "strong", `${name}${index === captainIndex ? " · Capitano" : ""}`);
        const profile = analysis.classifications[index].byCategory;
        add(caption, "small", `Attitudinale +: ${profile.Attitudinali.inflPos} · Sociale +: ${profile.Sociali.inflPos}`);
        label.appendChild(caption);
        candidates.appendChild(label);
        checkbox.addEventListener("change", () => {
          if (checkbox.checked) deputies.add(index);
          else deputies.delete(index);
          render();
          candidates.querySelector(`input[value="${index}"]`)?.focus();
        });
      });
      detail.replaceChildren();
      add(detail, "h3", `Consiglio selezionato: ${members.length} / ${sizeSelect.value} membri — 1 capitano e ${deputies.size} vice`);
      const stats = document.createElement("div");
      stats.className = "player-stats";
      [
        ["Minimo attitudinale +", ["Assente", "Bassa", "Media", "Alta"][council.attitudeFloor]],
        ["Minimo sociale +", ["Assente", "Bassa", "Media", "Alta"][council.socialFloor]],
        ["Compagne coperte", `${council.covered} / ${council.totalPeers}`],
        ["Copertura", council.totalPeers ? formatPercent(council.covered / council.totalPeers) : "Non applicabile"]
      ].forEach(([label, value]) => {
        const card = document.createElement("div");
        add(card, "span", label);
        add(card, "strong", String(value));
        stats.appendChild(card);
      });
      detail.appendChild(stats);
      add(detail, "p", "Ogni compagna esterna al consiglio conta una sola volta, anche se ha reciproci positivi con più membri. Aggiungendo un vice cambia anche il numero di compagne esterne su cui si calcola la percentuale.", "note");
      if (!council.totalPeers) add(detail, "p", "Tutte le giocatrici fanno parte del consiglio: non ci sono compagne esterne su cui calcolare la copertura.", "note");
      add(detail, "h3", "Membri del consiglio");
      detail.appendChild(renderPlayerTable(
        ["Giocatrice", "Ruolo", "Influenza attitudinale +", "Influenza sociale +", "Compagne esterne coperte", "Coperte solo da lei"],
        members.map((index) => [analysis.names[index], index === captainIndex ? "Capitano" : "Vicecapitano", analysis.classifications[index].byCategory.Attitudinali.inflPos, analysis.classifications[index].byCategory.Sociali.inflPos,
          council.peers.filter((peer) => peer.reachedBy.includes(index)).length,
          council.peers.filter((peer) => peer.reachedBy.length === 1 && peer.reachedBy[0] === index).length])
      ));
      add(detail, "h3", "Copertura della squadra");
      const groups = [
        ["Raggiunte da un membro", council.peers.filter((peer) => peer.reachedBy.length === 1), "captain-only"],
        ["Raggiunte da più membri", council.peers.filter((peer) => peer.reachedBy.length > 1), "captain-shared"],
        ["Non coperte", council.peers.filter((peer) => !peer.reachedBy.length), "captain-uncovered"]
      ];
      const chart = document.createElement("div");
      chart.className = "captain-coverage";
      chart.setAttribute("role", "img");
      chart.setAttribute("aria-label", groups.map(([label, peers]) => `${label}: ${peers.length}`).join("; "));
      groups.forEach(([label, peers, tone]) => {
        if (!peers.length) return;
        const segment = add(chart, "div", String(peers.length), tone);
        segment.style.flexGrow = peers.length;
        segment.title = `${label}: ${peers.length}`;
      });
      if (council.totalPeers) detail.appendChild(chart);
      const lists = document.createElement("div");
      lists.className = "captain-groups";
      groups.forEach(([label, peers, tone]) => {
        const group = add(lists, "div", "", tone);
        add(group, "h4", `${label} (${peers.length})`);
        add(group, "p", peers.map((peer) => analysis.names[peer.index]).join(", ") || "Nessuna");
      });
      detail.appendChild(lists);
      if (council.totalPeers) detail.appendChild(renderPlayerTable(["Compagna esterna", "Raggiunta da"], council.peers.map((peer) => [analysis.names[peer.index], peer.reachedBy.map((index) => analysis.names[index]).join(", ") || "Nessun membro"])));
    };
    let calculationVersion = 0;
    const suggest = async () => {
      const version = ++calculationVersion;
      fieldset.disabled = true;
      const size = Number(sizeSelect.value);
      const fixed = lockCaptain.checked ? captainIndex : null;
      suggestions.replaceChildren();
      const status = add(suggestions, "p", "Confronto dei consigli in corso…", "note");
      let best = [], examined = 0, ties = 0;
      const equalScore = (a, b) => a.attitudeFloor === b.attitudeFloor && a.socialFloor === b.socialFloor && a.profileSum === b.profileSum && a.covered === b.covered;
      for (const candidate of councilCandidates(analysis, size, fixed)) {
        const previous = best[0];
        best = rankCaptainPairs([...best, candidate]).slice(0, 10);
        if (!previous || !equalScore(previous, best[0])) ties = 1;
        else if (equalScore(candidate, best[0])) ties += 1;
        examined += 1;
        if (examined % 200 === 0) {
          status.textContent = `Confronto in corso: ${examined} consigli valutati…`;
          await new Promise((resolve) => setTimeout(resolve, 0));
          if (version !== calculationVersion) return;
        }
      }
      if (version !== calculationVersion) return;
      fieldset.disabled = false;
      if (!best.length) {
        status.textContent = "Nessun consiglio disponibile con questa composizione.";
        return;
      }
      const apply = (council) => {
        if (!council.members.includes(captainIndex)) captainIndex = council.members[0];
        captain.value = String(captainIndex);
        deputies.clear();
        council.members.filter((index) => index !== captainIndex).forEach((index) => deputies.add(index));
        render();
      };
      status.textContent = `${examined} consigli completi confrontati, ${ties} a pari merito al primo posto. Mostrati i migliori ${best.length}. ${fixed === null ? "Capitano modificabile tra i membri: il ruolo non cambia la valutazione." : `Capitano mantenuto: ${analysis.names[fixed]}.`}`;
      add(suggestions, "h3", `Consigli suggeriti: ${size} membri (1 capitano e ${size - 1} vice)`);
      const table = renderPlayerTable(
        ["Consiglio", "Minimo attitudinale +", "Minimo sociale +", "Somma livelli +", "Compagne coperte", "Copertura", "Azione"],
        best.map((council) => [council.members.map((index) => analysis.names[index]).join(", "), ["Assente", "Bassa", "Media", "Alta"][council.attitudeFloor], ["Assente", "Bassa", "Media", "Alta"][council.socialFloor], council.profileSum, `${council.covered} / ${council.totalPeers}`, council.totalPeers ? formatPercent(council.covered / council.totalPeers) : "Non applicabile", ""])
      );
      table.classList.add("council-ranking");
      table.querySelectorAll("tbody tr").forEach((row, index) => {
        const button = add(row.lastElementChild, "button", "Usa questo consiglio");
        button.type = "button";
        button.addEventListener("click", () => apply(best[index]));
      });
      suggestions.appendChild(table);
      apply(best[0]);
    };
    sizeSelect.addEventListener("change", () => { suggest(); });
    lockCaptain.addEventListener("change", () => { suggest(); });
    captain.addEventListener("change", () => {
      const next = Number(captain.value);
      if (deputies.delete(next)) deputies.add(captainIndex);
      captainIndex = next;
      suggest();
    });
    render();
    suggest();
    return section;
  }

  function renderCaptainSection(analysis) {
    const section = document.createElement("div");
    const control = document.createElement("label");
    control.className = "player-control";
    control.appendChild(document.createTextNode("Composizione"));
    const mode = document.createElement("select");
    mode.add(new Option("Capitano e un vice", "pair"));
    mode.add(new Option("Consiglio: capitano e più vice", "council"));
    control.appendChild(mode);
    const content = document.createElement("div");
    section.append(control, content);
    const panels = new Map();
    const render = () => {
      if (!panels.has(mode.value)) panels.set(mode.value, mode.value === "council" ? renderCouncilSection(analysis) : renderCaptainPairSection(analysis));
      content.replaceChildren(panels.get(mode.value));
    };
    mode.addEventListener("change", render);
    render();
    return section;
  }

  function getPlayerDetails(analysis, index) {
    const name = analysis.names[index];
    const key = normalizeName(name);
    const nameColumn = findNameColumn(analysis.headers);
    const givenByCategory = Object.fromEntries(CATEGORIES.map((category) => [category, { positive: 0, negative: 0 }]));
    const knownNames = new Set(analysis.names.map(normalizeName));
    const questions = analysis.questionMeta.map((meta, questionIndex) => {
      const received = [];
      const given = [];
      analysis.rows.forEach((row) => {
        const picks = [...new Set(splitNames(row[nameColumn + 1 + questionIndex] || "").map(normalizeName))];
        if (picks.includes(key)) received.push(row[nameColumn]);
        if (normalizeName(row[nameColumn] || "") === key) {
          given.push(row[nameColumn + 1 + questionIndex] || "Nessuna scelta");
          if (meta.category) {
            givenByCategory[meta.category][meta.positive ? "positive" : "negative"] += picks.filter((pick) => pick !== key && knownNames.has(pick)).length;
          }
        }
      });
      return { ...meta, given: given.join("; ") || "Nessuna risposta", received };
    });
    const relationships = analysis.names.flatMap((other, otherIndex) => {
      if (otherIndex === index) return [];
      const m = analysis.matrices;
      return [{
        name: other,
        positiveGiven: m.posMatrix[index][otherIndex],
        positiveReceived: m.posMatrix[otherIndex][index],
        negativeGiven: m.negMatrix[index][otherIndex],
        negativeReceived: m.negMatrix[otherIndex][index],
        reciprocalPositive: m.reciprociPos[index][otherIndex],
        reciprocalNegative: m.reciprociNeg[index][otherIndex],
        bond: m.forzaLegami[index][otherIndex],
        antagonism: m.forzaAntagonismo[index][otherIndex],
        unreturnedGiven: m.nonRicambiatePos[index][otherIndex],
        unreturnedReceived: m.nonRicambiatePos[otherIndex][index]
      }];
    });
    return { name, questions, relationships, givenByCategory };
  }

  function renderPlayerTable(headers, rows) {
    const wrap = document.createElement("div");
    wrap.className = "table-wrap player-table-wrap";
    const table = document.createElement("table");
    table.className = "matrix-table";
    const head = table.createTHead().insertRow();
    headers.forEach((label) => {
      const cell = document.createElement("th");
      cell.scope = "col";
      cell.textContent = label;
      head.appendChild(cell);
    });
    const body = table.createTBody();
    rows.forEach((values) => {
      const row = body.insertRow();
      values.forEach((value, index) => {
        const cell = document.createElement(index ? "td" : "th");
        if (!index) cell.scope = "row";
        cell.textContent = value;
        row.appendChild(cell);
      });
    });
    wrap.appendChild(table);
    return wrap;
  }

  function renderPlayerBars(title, rows, series) {
    const chart = document.createElement("section");
    chart.className = "player-chart";
    const heading = document.createElement("h3");
    heading.textContent = title;
    chart.appendChild(heading);
    const maximum = Math.max(1, ...rows.flatMap((row) => row.values));
    rows.forEach((row) => {
      const group = document.createElement("div");
      group.className = "player-bar-group";
      const label = document.createElement("strong");
      label.textContent = row.name;
      group.appendChild(label);
      row.values.forEach((value, index) => {
        const line = document.createElement("div");
        line.className = "player-bar-line";
        const caption = document.createElement("span");
        caption.textContent = series[index].label;
        const track = document.createElement("div");
        track.className = "player-bar-track";
        const bar = document.createElement("div");
        bar.className = `player-bar ${series[index].tone}`;
        bar.style.width = `${value / maximum * 100}%`;
        track.appendChild(bar);
        track.setAttribute("aria-hidden", "true");
        const number = document.createElement("strong");
        number.textContent = formatNumber(value);
        line.append(caption, track, number);
        group.appendChild(line);
      });
      chart.appendChild(group);
    });
    return chart;
  }

  function renderPlayerNetwork(name, relationships, metric, label) {
    const wrapper = document.createElement("div");
    wrapper.className = "player-network";
    const connections = relationships.filter((row) => row[metric] > 0);
    if (!connections.length) {
      const empty = document.createElement("p");
      empty.className = "note";
      empty.textContent = "Nessun legame per questo indicatore.";
      wrapper.appendChild(empty);
      return wrapper;
    }
    const ns = "http://www.w3.org/2000/svg";
    const svgElement = (tag, attrs, text) => {
      const el = document.createElementNS(ns, tag);
      Object.entries(attrs).forEach(([key, value]) => el.setAttribute(key, value));
      if (text != null) el.textContent = text;
      return el;
    };
    const height = Math.max(320, connections.length * 52 + 40);
    const svg = svgElement("svg", { viewBox: `0 0 800 ${height}`, role: "img", "aria-label": `${label}: relazioni di ${name}` });
    svg.appendChild(svgElement("title", {}, `${label} — ${name}`));
    const maximum = Math.max(...connections.map((row) => row[metric]));
    connections.forEach((row, index) => {
      const y = 40 + index * (height - 80) / Math.max(1, connections.length - 1);
      const line = svgElement("line", { x1: 220, y1: height / 2, x2: 500, y2: y, stroke: "#688d83", "stroke-width": 1 + row[metric] / maximum * 5 });
      line.setAttribute("data-player-link", row.name);
      line.setAttribute("data-value", row[metric]);
      line.setAttribute("data-y", y + 5);
      line.appendChild(svgElement("title", {}, `${row.name}: ${row[metric]}`));
      svg.appendChild(line);
      svg.appendChild(svgElement("circle", { cx: 500, cy: y, r: 7, fill: "#688d83" }));
      svg.appendChild(svgElement("text", { x: 518, y: y + 5, "font-size": 14, fill: "#1c201a" }, `${row.name} (${row[metric]})`));
    });
    svg.appendChild(svgElement("circle", { cx: 220, cy: height / 2, r: 12, fill: "#b65a2a" }));
    svg.appendChild(svgElement("text", { x: 200, y: height / 2 + 5, "text-anchor": "end", "font-size": 14, "font-weight": "bold", fill: "#1c201a" }, name));
    wrapper.appendChild(svg);
    return wrapper;
  }

  function playerComparisonDelta(target, delta, lowerIsBetter, ordinal = false) {
    if (!Number.isFinite(delta) || delta === 0) return;
    const indicator = document.createElement("span");
    const better = lowerIsBetter ? delta < 0 : delta > 0;
    indicator.className = `player-delta ${better ? "player-delta-good" : "player-delta-bad"}`;
    const direction = delta > 0 ? "▲" : "▼";
    indicator.textContent = ordinal ? direction : `${direction} ${delta > 0 ? "+" : ""}${formatNumber(delta)}`;
    indicator.setAttribute("aria-label", ordinal ? (better ? "Miglioramento della classificazione" : "Peggioramento della classificazione") : `${better ? "Miglioramento" : "Peggioramento"}: ${delta > 0 ? "+" : ""}${formatNumber(delta)}`);
    target.appendChild(indicator);
  }

  function comparePlayerPanels(panelA, panelB) {
    const cardsA = Array.from(panelA.querySelectorAll(".player-stats > div"));
    const cardsB = Array.from(panelB.querySelectorAll(".player-stats > div"));
    cardsB.forEach((card, index) => {
      const previous = cardsA[index]?.querySelector("strong");
      const current = card.querySelector("strong");
      if (!previous || !current) return;
      const label = card.querySelector("span").textContent;
      const lower = /negative|negativi|antagonismo|non ricambiate/i.test(label);
      playerComparisonDelta(card, Number(current.textContent.replace(",", ".")) - Number(previous.textContent.replace(",", ".")), lower);
    });
    const tablesA = Array.from(panelA.querySelectorAll(".player-table-wrap table"));
    const tablesB = Array.from(panelB.querySelectorAll(".player-table-wrap table"));
    tablesB.forEach((table, index) => { if (tablesA[index]) compareTables(tablesA[index], table); });
    comparePlayerCharts(panelA, panelB);
    syncDualScroll(panelA, panelB);
  }

  function comparePlayerCharts(panelA, panelB) {
    const chartsA = Array.from(panelA.querySelectorAll(".player-chart"));
    panelB.querySelectorAll(".player-chart").forEach(chartB => {
      const title = chartB.querySelector("h3")?.textContent;
      const chartA = chartsA.find(chart => chart.querySelector("h3")?.textContent === title);
      if (!chartA) return;
      const groupsA = new Map(Array.from(chartA.querySelectorAll(".player-bar-group"), group => [group.querySelector("strong")?.textContent, group]));
      chartB.querySelectorAll(".player-bar-group").forEach(groupB => {
        const groupA = groupsA.get(groupB.querySelector("strong")?.textContent);
        if (!groupA) return;
        const linesA = Array.from(groupA.querySelectorAll(".player-bar-line"));
        groupB.querySelectorAll(".player-bar-line").forEach((line, index) => {
          const before = linesA[index]?.querySelector("strong");
          const after = line.querySelector("strong");
          if (!before || !after) return;
          const caption = line.querySelector("span")?.textContent || "";
          playerComparisonDelta(after, Number(after.textContent.replace(",", ".")) - Number(before.textContent.replace(",", ".")), lowerComparisonIsBetter(`${title} ${caption}`));
        });
      });
    });
    const selectA = panelA.querySelector(".player-section select"), selectB = panelB.querySelector(".player-section select");
    if (!selectA || !selectB || selectA.value !== selectB.value) return;
    const graphB = panelB.querySelector(".player-network svg");
    const metricLabel = selectB.options[selectB.selectedIndex]?.textContent || "";
    const metricChartA = chartsA.find(chart => chart.querySelector("h3")?.textContent === metricLabel);
    const metricChartB = Array.from(panelB.querySelectorAll(".player-chart")).find(chart => chart.querySelector("h3")?.textContent === metricLabel);
    if (!metricChartA || !metricChartB) return;
    const chartValues = chart => new Map(Array.from(chart.querySelectorAll(".player-bar-group"), group => [group.querySelector("strong")?.textContent, Number(group.querySelector(".player-bar-line strong")?.firstChild?.textContent.replace(",", "."))]));
    const old = chartValues(metricChartA), current = chartValues(metricChartB);
    const disappeared = [...current].filter(([name, value]) => value === 0 && old.get(name) > 0);
    if (disappeared.length) {
      const note = document.createElement("p"); note.className = "note comparison-network-note";
      note.textContent = `Legami passati a zero: ${disappeared.map(([name]) => `${name} (${formatNumber(old.get(name))} → 0)`).join(", ")}.`;
      panelB.querySelector(".player-network").appendChild(note);
    }
    if (!graphB) return;
    graphB.querySelectorAll("[data-player-link]").forEach(el => {
      const name = el.getAttribute("data-player-link");
      if (!old.has(name)) return;
      const delta = Number(el.getAttribute("data-value")) - old.get(name);
      if (!delta) return;
      const text = document.createElementNS("http://www.w3.org/2000/svg", "text");
      text.setAttribute("x", "690"); text.setAttribute("y", el.getAttribute("data-y"));
      text.setAttribute("font-size", "14"); text.setAttribute("font-weight", "bold");
      const better = lowerComparisonIsBetter(selectB.options[selectB.selectedIndex]?.textContent || "") ? delta < 0 : delta > 0;
      text.setAttribute("fill", better ? "#176d3c" : "#ad2822");
      text.setAttribute("class", "comparison-network-note");
      text.textContent = `${delta > 0 ? "▲ +" : "▼ "}${formatNumber(delta)}`;
      graphB.appendChild(text);
    });
  }

  function compareVisualSummaries(panelA, panelB) {
    const categoryA = panelA.querySelector('.team-category-filters [aria-pressed="true"]')?.textContent;
    const categoryB = panelB.querySelector('.team-category-filters [aria-pressed="true"]')?.textContent;
    if (categoryA !== categoryB) return;
    const cardsA = new Map(Array.from(panelA.querySelectorAll(".summary-card"), card => [card.querySelector(".label")?.textContent, card]));
    panelB.querySelectorAll(".summary-card").forEach(card => {
      const label = card.querySelector(".label")?.textContent;
      const before = cardsA.get(label)?.querySelector("strong"), after = card.querySelector("strong");
      if (!before || !after) return;
      const parse = el => { const match = el.textContent.match(/^(\d+)(?: passaggi)?$/); return match ? Number(match[1]) : null; };
      const a = parse(before), b = parse(after);
      if (a !== null && b !== null && label === "Senza scelte ricambiate") playerComparisonDelta(card, b - a, true);
    });
    const methodA = panelA.querySelectorAll(".summary-method p:first-of-type strong");
    const methodB = panelB.querySelectorAll(".summary-method p:first-of-type strong");
    methodB.forEach((value, index) => {
      const a = comparisonValue(methodA[index]), b = comparisonValue(value);
      if (a !== null && b !== null) playerComparisonDelta(value, b - a, false);
    });
    const listsA = new Map(Array.from(panelA.querySelectorAll(".top-questions-card"), card => [card.querySelector("h3")?.textContent.trim(), card]));
    panelB.querySelectorAll(".top-questions-card").forEach(cardB => {
      const cardA = listsA.get(cardB.querySelector("h3")?.textContent.trim());
      if (!cardA) return;
      const itemKey = item => `${item.closest(".top-questions-column")?.querySelector("h4")?.textContent || ""}::${item.querySelector("span")?.textContent}`;
      const old = new Map(Array.from(cardA.querySelectorAll(".top-questions-item"), item => [itemKey(item), item]));
      cardB.querySelectorAll(".top-questions-item").forEach(item => {
        const previous = old.get(itemKey(item));
        if (!previous) return;
        const before = previous.querySelector(".top-questions-count"), after = item.querySelector(".top-questions-count");
        const lower = Boolean(item.closest(".top-questions-negative")) || Boolean(cardB.closest(".top-questions-negative"));
        playerComparisonDelta(after, Number(after.textContent) - Number(before.textContent), lower);
      });
    });
    const canvasesA = Array.from(panelA.querySelectorAll("canvas"));
    panelB.querySelectorAll("canvas").forEach((canvas, index) => {
      const a = canvasesA[index]?._networkState, b = canvas._networkState;
      if (!a || !b) return;
      const key = (state, edge) => JSON.stringify(edge.map(i => state.nodes[i].name).sort());
      const old = new Map(a.edges.map((edge, i) => [key(a, edge), a.strengths[i]]));
      const current = new Map(b.edges.map((edge, i) => [key(b, edge), b.strengths[i]]));
      const common = new Set(a.nodes.map(node => node.name).filter(name => b.nodes.some(node => node.name === name)));
      b.edgeDeltas = b.edges.map((edge, i) => edge.every(n => common.has(b.nodes[n].name)) ? b.strengths[i] - (old.get(key(b, edge)) || 0) : 0);
      const removed = a.edges.filter(edge => edge.every(n => common.has(a.nodes[n].name)) && !current.has(key(a, edge)));
      const changes = b.edgeDeltas.filter(Boolean).length + removed.length;
      const note = document.createElement("p"); note.className = "note comparison-network-note";
      note.textContent = `Grafo B rispetto ad A: ${changes} legami cambiati. Blu: forza aumentata o legame nuovo; arancione: forza diminuita. ${removed.length ? `Legami scomparsi: ${removed.map(edge => edge.map(i => a.nodes[i].name).join(" – ")).join(", ")}.` : ""} Il colore indica la variazione, non un giudizio di valore.`;
      canvas.parentElement.appendChild(note);
      drawNetwork(canvas.getContext("2d"), b);
    });
  }

  function renderPlayerComparison({ datasetA, datasetB }) {
    const section = document.createElement("div");
    const heading = document.createElement("h2");
    heading.textContent = "Confronto schede giocatrice";
    section.appendChild(heading);
    const modeLabel = document.createElement("label");
    modeLabel.className = "player-control";
    modeLabel.appendChild(document.createTextNode("Tipo di confronto"));
    const mode = document.createElement("select");
    mode.add(new Option("Stessa giocatrice nei dataset A e B", "datasets"));
    mode.add(new Option("Due giocatrici nello stesso dataset", "players"));
    mode.value = playerCompareMode;
    modeLabel.appendChild(mode);
    section.appendChild(modeLabel);
    const controls = document.createElement("div");
    const panels = document.createElement("div");
    panels.className = "dual-view";
    const legend = document.createElement("p");
    legend.className = "note";
    legend.textContent = "Le variazioni nella scheda a destra sono calcolate rispetto a quella a sinistra. Verde: miglioramento; rosso: peggioramento. Le frecce indicano aumento o diminuzione.";
    section.append(controls, legend, panels);

    const addSelect = (labelText, values, selected, onChange) => {
      const label = document.createElement("label");
      label.className = "player-control";
      label.appendChild(document.createTextNode(labelText));
      const select = document.createElement("select");
      values.forEach(([value, text]) => select.add(new Option(text, value)));
      select.value = selected;
      select.addEventListener("change", () => onChange(select.value));
      label.appendChild(select);
      controls.appendChild(label);
    };
    const addPanel = (dataset, name) => {
      const panel = document.createElement("div");
      panel.className = "view-panel";
      const label = document.createElement("p");
      label.className = "note";
      label.textContent = dataset.name;
      panel.appendChild(label);
      if (dataset.analysis.names.includes(name)) {
        panel.appendChild(renderPlayerSection(dataset.analysis, name));
      } else {
        const note = document.createElement("p");
        note.className = "note";
        note.textContent = `${name} non è presente in questo dataset.`;
        panel.appendChild(note);
      }
      panels.appendChild(panel);
    };
    const render = () => {
      controls.replaceChildren();
      panels.replaceChildren();
      if (playerCompareMode === "datasets") {
        const names = [...new Set([...datasetA.analysis.names, ...datasetB.analysis.names])];
        if (!names.includes(playerCompareName)) playerCompareName = names[0];
        if (!names.length) return;
        addSelect("Giocatrice", names.map((name) => [name, name]), playerCompareName, (value) => {
          playerCompareName = value;
          render();
        });
        addPanel(datasetA, playerCompareName);
        addPanel(datasetB, playerCompareName);
        if (datasetA.analysis.names.includes(playerCompareName) && datasetB.analysis.names.includes(playerCompareName)) {
          comparePlayerPanels(panels.children[0], panels.children[1]);
        }
      } else {
        const available = getVisibleDatasets();
        if (!available.some((dataset) => dataset.id === playerCompareDatasetId)) playerCompareDatasetId = datasetA.id;
        const dataset = available.find((entry) => entry.id === playerCompareDatasetId);
        addSelect("Dataset", available.map((entry) => [entry.id, entry.name]), dataset.id, (value) => {
          playerCompareDatasetId = value;
          render();
        });
        const names = dataset.analysis.names;
        if (!names.length) return;
        [0, 1].forEach((index) => {
          if (!names.includes(playerCompareNames[index])) playerCompareNames[index] = names[index] || names[0];
          addSelect(`Giocatrice ${index + 1}`, names.map((name) => [name, name]), playerCompareNames[index], (value) => {
            playerCompareNames[index] = value;
            render();
          });
          addPanel(dataset, playerCompareNames[index]);
        });
        comparePlayerPanels(panels.children[0], panels.children[1]);
      }
    };
    let syncingMetric = false;
    panels.addEventListener("change", event => {
      if (syncingMetric || panels.children.length !== 2 || !panels.children[0].querySelector(".player-section") || !panels.children[1].querySelector(".player-section")) return;
      const sourcePanel = event.target.closest(".view-panel");
      if (sourcePanel && event.target.matches(".player-section select")) {
        const otherPanel = sourcePanel === panels.children[0] ? panels.children[1] : panels.children[0];
        const other = otherPanel.querySelector(".player-section select");
        if (other && other.value !== event.target.value) {
          syncingMetric = true;
          other.value = event.target.value;
          other.dispatchEvent(new Event("change", { bubbles: true }));
          syncingMetric = false;
        }
      }
      panels.children[1].querySelectorAll(".player-delta, .comparison-network-note").forEach(el => el.remove());
      comparePlayerPanels(panels.children[0], panels.children[1]);
    });
    mode.addEventListener("change", () => {
      playerCompareMode = mode.value;
      render();
    });
    render();
    return section;
  }

  function renderPlayerSection(analysis, fixedName = null) {
    const section = document.createElement("div");
    section.className = "player-section";
    const heading = document.createElement("h2");
    heading.textContent = "Scheda giocatrice";
    section.appendChild(heading);
    if (!analysis.names.length) return section;
    const control = document.createElement("label");
    control.className = "player-control";
    control.appendChild(document.createTextNode("Giocatrice"));
    const select = document.createElement("select");
    analysis.names.forEach((name, index) => select.add(new Option(name, index)));
    select.value = String(fixedName === null ? (playerSelections.get(analysis) || 0) : analysis.names.indexOf(fixedName));
    control.appendChild(select);
    if (fixedName === null) section.appendChild(control);
    const content = document.createElement("div");
    section.appendChild(content);
    const metrics = [
      ["positiveReceived", "Scelte positive ricevute"], ["positiveGiven", "Scelte positive date"],
      ["negativeReceived", "Scelte negative ricevute"], ["negativeGiven", "Scelte negative date"],
      ["reciprocalPositive", "Reciproci positivi"], ["reciprocalNegative", "Reciproci negativi"],
      ["bond", "Forza legami"], ["antagonism", "Forza antagonismo"],
      ["unreturnedGiven", "Positive date e non ricambiate"], ["unreturnedReceived", "Positive ricevute e non ricambiate"]
    ];
    let selectedMetric = metrics[0][0];
    const render = () => {
      const index = Number(select.value);
      if (fixedName === null) playerSelections.set(analysis, index);
      const details = getPlayerDetails(analysis, index);
      const summary = analysis.summaryRows[index];
      const classification = analysis.classifications[index];
      content.replaceChildren();
      const title = document.createElement("h3");
      title.textContent = details.name;
      content.appendChild(title);
      const labels = document.createElement("p");
      labels.className = "player-labels";
      labels.textContent = classification.label;
      content.appendChild(labels);
      const cards = document.createElement("div");
      cards.className = "player-stats";
      metrics.forEach(([key, label]) => {
        const card = document.createElement("div");
        const caption = document.createElement("span");
        caption.textContent = label;
        const value = document.createElement("strong");
        value.textContent = formatNumber(details.relationships.reduce((sum, row) => sum + row[key], 0));
        card.append(caption, value);
        cards.appendChild(card);
      });
      content.appendChild(cards);
      const balance = document.createElement("p");
      balance.textContent = `Equilibrio relazionale: ${classification.equilibrio}`;
      content.appendChild(balance);
      content.appendChild(renderPlayerTable(
        ["Ambito", "Scelte ricevute +", "Scelte ricevute −", "Influenza positiva", "Influenza negativa", "Etichetta"],
        [
          ["Totale", summary.positiveReceived.Totali, summary.negativeReceived.Totali, classification.inflPos, classification.inflNeg, classification.label],
          ...CATEGORIES.map((category) => [category, summary.positiveReceived[category], summary.negativeReceived[category], classification.byCategory[category].inflPos, classification.byCategory[category].inflNeg, classification.byCategory[category].label])
        ]
      ));
      const note = document.createElement("p");
      note.className = "note";
      note.textContent = "Le influenze mantengono il confronto con la media dell’intera squadra. I grafici e le relazioni includono solo la giocatrice selezionata. Le etichette descrivono le percezioni espresse nelle risposte.";
      content.appendChild(note);
      content.appendChild(renderPlayerBars("Scelte ricevute per categoria", CATEGORIES.map((category) => ({
        name: category, values: [summary.positiveReceived[category], summary.negativeReceived[category]]
      })), [{ label: "Positive", tone: "positive" }, { label: "Negative", tone: "negative" }]));
      content.appendChild(renderPlayerBars("Scelte date per categoria", CATEGORIES.map((category) => ({
        name: category, values: [details.givenByCategory[category].positive, details.givenByCategory[category].negative]
      })), [{ label: "Positive", tone: "positive" }, { label: "Negative", tone: "negative" }]));
      const relationHeading = document.createElement("h3");
      relationHeading.textContent = "Relazioni con le compagne";
      content.appendChild(relationHeading);
      const metricControl = document.createElement("label");
      metricControl.className = "player-control";
      metricControl.appendChild(document.createTextNode("Indicatore del grafico e della rete"));
      const metricSelect = document.createElement("select");
      metrics.forEach(([key, label]) => metricSelect.add(new Option(label, key)));
      metricSelect.value = selectedMetric;
      metricControl.appendChild(metricSelect);
      content.appendChild(metricControl);
      const graphs = document.createElement("div");
      content.appendChild(graphs);
      const renderGraphs = () => {
        selectedMetric = metricSelect.value;
        const label = metrics.find(([key]) => key === selectedMetric)[1];
        const ordered = [...details.relationships].sort((a, b) => b[selectedMetric] - a[selectedMetric]);
        graphs.replaceChildren(renderPlayerBars(label, ordered.map((row) => ({ name: row.name, values: [row[selectedMetric]] })), [{ label: "Valore", tone: /negative|Negative|antagonism/.test(selectedMetric) ? "negative" : "positive" }]));
        const graphNote = document.createElement("p");
        graphNote.className = "note";
        graphNote.textContent = `${label}: ogni collegamento riguarda ${details.name}; tra parentesi il valore. La rete esclude i legami tra le altre compagne e quelli con valore zero.`;
        graphs.append(graphNote, renderPlayerNetwork(details.name, ordered, selectedMetric, label));
      };
      metricSelect.addEventListener("change", renderGraphs);
      renderGraphs();
      content.appendChild(renderPlayerTable(["Compagna", ...metrics.map(([, label]) => label)], details.relationships.map((row) => [row.name, ...metrics.map(([key]) => row[key])])));
      const questionHeading = document.createElement("h3");
      questionHeading.textContent = "Dettaglio per domanda";
      content.appendChild(questionHeading);
      const questionNote = document.createElement("p");
      questionNote.className = "note";
      questionNote.textContent = "Tutte le risposte date e i nomi di chi ha scelto la giocatrice. Le domande senza categoria sono visibili qui ma, come nelle analisi generali, sono escluse dai conteggi.";
      content.appendChild(questionNote);
      content.appendChild(renderPlayerTable(["Domanda", "Categoria", "Segno", "Scelte date", "Scelte ricevute da", "Numero ricevute"], details.questions.map((question) => [question.question, question.category || "Non classificata", question.positive ? "+" : "−", question.given, question.received.join(", ") || "Nessuna scelta", question.received.length])));
    };
    select.addEventListener("change", render);
    render();
    return section;
  }

  function renderResponsesSection(analysis) {
    const section = document.createElement("div");
    const heading = document.createElement("h2");
    heading.textContent = "Risposte del modulo";
    section.appendChild(heading);

    const note = document.createElement("p");
    note.className = "note";
    note.textContent = "Naviga per atleta e consulta tutte le risposte organizzate per categoria.";
    section.appendChild(note);

    const list = document.createElement("div");
    list.className = "responses-list";
    section.appendChild(list);

    const responseData = buildResponsesData(analysis);

    list.innerHTML = "";
    responseData.forEach((item) => {
      const details = document.createElement("details");
      details.className = "response-card";

      const summary = document.createElement("summary");
      const title = document.createElement("span");
      title.textContent = item.name;
      const meta = document.createElement("span");
      meta.className = "response-meta";
      meta.textContent = `${item.counts.positive} positive · ${item.counts.negative} negative`;
      summary.appendChild(title);
      summary.appendChild(meta);
      details.appendChild(summary);

      const grid = document.createElement("div");
      grid.className = "response-grid";

      item.groups.forEach((group) => {
        const groupEl = document.createElement("div");
        groupEl.className = "response-group";
        const h4 = document.createElement("h4");
        h4.textContent = group.title;
        const pill = document.createElement("span");
        pill.className = "response-pill";
        pill.textContent = group.count;
        h4.appendChild(pill);
        groupEl.appendChild(h4);

        const items = document.createElement("div");
        items.className = "response-items";
        group.items.forEach((entry) => {
          const row = document.createElement("div");
          row.className = `response-item ${entry.sentiment || ""}`.trim();

          const question = document.createElement("div");
          question.className = "response-question";
          question.textContent = entry.question;

          const answer = document.createElement("div");
          answer.className = "response-answer";
          if (entry.answer) {
            answer.textContent = entry.answer;
          } else {
            answer.textContent = "Nessuna risposta";
            answer.classList.add("empty");
          }

          row.appendChild(question);
          row.appendChild(answer);
          items.appendChild(row);
        });
        groupEl.appendChild(items);
        grid.appendChild(groupEl);
      });

      details.appendChild(grid);
      list.appendChild(details);
    });

    return section;
  }

  function renderTopQuestionsSection(analysis) {
    const section = document.createElement("div");
    const heading = document.createElement("h2");
    heading.textContent = "Domande con pi\u00f9 risposte ricevute";
    section.appendChild(heading);

    const note = document.createElement("p");
    note.className = "note";
    note.textContent = "Per ogni atleta mostra le domande con pi\u00f9 risposte positive e negative ricevute.";
    section.appendChild(note);

    const controls = document.createElement("div");
    controls.className = "top-questions-controls";
    const label = document.createElement("label");
    label.textContent = "Numero di domande per atleta";
    const input = document.createElement("input");
    input.type = "number";
    input.min = "1";
    const maxLimit = Math.max(analysis.questionStats.posLabels.length, analysis.questionStats.negLabels.length, 1);
    input.max = String(maxLimit);
    input.value = "3";
    label.appendChild(input);
    controls.appendChild(label);
    section.appendChild(controls);

    const list = document.createElement("div");
    list.className = "top-questions-list";
    section.appendChild(list);

    const renderList = (limit) => {
      list.innerHTML = "";
      analysis.names.forEach((name, index) => {
        const card = document.createElement("div");
        card.className = "response-card top-questions-card";

        const title = document.createElement("h3");
        title.textContent = name;
        card.appendChild(title);

        const grid = document.createElement("div");
        grid.className = "top-questions-grid";

        grid.appendChild(renderTopQuestionColumn(
          "Positive ricevute",
          analysis.questionStats.posLabels,
          analysis.questionStats.posReceivedByQuestion[index],
          limit,
          "positive"
        ));
        grid.appendChild(renderTopQuestionColumn(
          "Negative ricevute",
          analysis.questionStats.negLabels,
          analysis.questionStats.negReceivedByQuestion[index],
          limit,
          "negative"
        ));

        card.appendChild(grid);
        list.appendChild(card);
      });
    };

    const normalizeLimit = () => {
      const parsed = Number.parseInt(input.value, 10);
      const safe = Number.isFinite(parsed) ? parsed : 1;
      return Math.max(1, Math.min(maxLimit, safe));
    };

    input.addEventListener("input", () => {
      const limit = normalizeLimit();
      input.value = String(limit);
      renderList(limit);
    });

    renderList(normalizeLimit());
    return section;
  }

  function renderTopRecipientsSection(analysis) {
    const section = document.createElement("div");
    const heading = document.createElement("h2");
    heading.textContent = "Atlete pi\u00f9 scelte per domanda";
    section.appendChild(heading);

    const note = document.createElement("p");
    note.className = "note";
    note.textContent = "Per ogni domanda mostra le atlete che hanno ricevuto pi\u00f9 risposte.";
    section.appendChild(note);

    const controls = document.createElement("div");
    controls.className = "top-questions-controls";
    const label = document.createElement("label");
    label.textContent = "Numero di atlete per domanda";
    const input = document.createElement("input");
    input.type = "number";
    input.min = "1";
    input.max = String(Math.max(analysis.names.length, 1));
    input.value = "3";
    label.appendChild(input);
    controls.appendChild(label);
    section.appendChild(controls);

    const list = document.createElement("div");
    list.className = "top-questions-list";
    section.appendChild(list);

    const renderList = (limit) => {
      list.innerHTML = "";
      const grid = document.createElement("div");
      grid.className = "top-questions-grid";
      const posGroup = document.createElement("div");
      const posHeading = document.createElement("h3");
      posHeading.textContent = "Domande positive";
      posGroup.appendChild(posHeading);
      const posList = document.createElement("div");
      posList.className = "top-questions-list";
      analysis.questionStats.posLabels.forEach((question, index) => {
        posList.appendChild(renderTopRecipientsQuestionCard(
          question,
          analysis.names,
          analysis.questionStats.posReceivedByQuestion,
          index,
          limit,
          "positive"
        ));
      });
      posGroup.appendChild(posList);
      grid.appendChild(posGroup);

      const negGroup = document.createElement("div");
      const negHeading = document.createElement("h3");
      negHeading.textContent = "Domande negative";
      negGroup.appendChild(negHeading);
      const negList = document.createElement("div");
      negList.className = "top-questions-list";
      analysis.questionStats.negLabels.forEach((question, index) => {
        negList.appendChild(renderTopRecipientsQuestionCard(
          question,
          analysis.names,
          analysis.questionStats.negReceivedByQuestion,
          index,
          limit,
          "negative"
        ));
      });
      negGroup.appendChild(negList);
      grid.appendChild(negGroup);
      list.appendChild(grid);
    };

    const normalizeLimit = () => {
      const parsed = Number.parseInt(input.value, 10);
      const safe = Number.isFinite(parsed) ? parsed : 1;
      const max = Math.max(analysis.names.length, 1);
      return Math.max(1, Math.min(max, safe));
    };

    input.addEventListener("input", () => {
      const limit = normalizeLimit();
      input.value = String(limit);
      renderList(limit);
    });

    renderList(normalizeLimit());
    return section;
  }

  function renderTopRecipientsQuestionCard(question, names, matrixByAthlete, questionIndex, limit, tone) {
    const card = document.createElement("div");
    card.className = "response-card top-questions-card";
    if (tone === "positive") {
      card.classList.add("top-questions-positive");
    } else if (tone === "negative") {
      card.classList.add("top-questions-negative");
    }

    const title = document.createElement("h3");
    title.textContent = question;
    card.appendChild(title);

    const items = buildTopRecipientsList(names, matrixByAthlete, questionIndex, limit);
    if (!items.length) {
      const empty = document.createElement("p");
      empty.className = "note";
      empty.textContent = "Nessuna risposta.";
      card.appendChild(empty);
      return card;
    }

    const list = document.createElement("ol");
    list.className = "top-questions-items";
    items.forEach((item) => {
      const li = document.createElement("li");
      li.className = "top-questions-item";
      const label = document.createElement("span");
      label.textContent = item.label;
      const count = document.createElement("span");
      count.className = "top-questions-count";
      count.textContent = item.count;
      li.appendChild(label);
      li.appendChild(count);
      list.appendChild(li);
    });
    card.appendChild(list);
    return card;
  }

  function renderTopQuestionColumn(title, labels, counts = [], limit, tone) {
    const column = document.createElement("div");
    column.className = "top-questions-column";
    if (tone === "positive") {
      column.classList.add("top-questions-positive");
    } else if (tone === "negative") {
      column.classList.add("top-questions-negative");
    }

    const heading = document.createElement("h4");
    heading.textContent = title;
    column.appendChild(heading);

    const items = buildTopQuestionList(labels, counts, limit);
    if (!items.length) {
      const empty = document.createElement("p");
      empty.className = "note";
      empty.textContent = "Nessuna risposta.";
      column.appendChild(empty);
      return column;
    }

    const list = document.createElement("ol");
    list.className = "top-questions-items";
    items.forEach((item) => {
      const li = document.createElement("li");
      li.className = "top-questions-item";
      const label = document.createElement("span");
      label.textContent = item.label;
      const count = document.createElement("span");
      count.className = "top-questions-count";
      count.textContent = item.count;
      li.appendChild(label);
      li.appendChild(count);
      list.appendChild(li);
    });
    column.appendChild(list);

    return column;
  }

  function buildTopQuestionList(labels, counts, limit) {
    return labels
      .map((label, index) => ({ label, count: counts[index] || 0, index }))
      .filter((item) => item.count > 0)
      .sort((a, b) => (b.count === a.count ? a.index - b.index : b.count - a.count))
      .slice(0, limit);
  }

  function buildTopRecipientsList(names, matrixByAthlete, questionIndex, limit) {
    return names
      .map((name, index) => ({
        label: name,
        count: (matrixByAthlete[index] || [])[questionIndex] || 0,
        index
      }))
      .filter((item) => item.count > 0)
      .sort((a, b) => (b.count === a.count ? a.index - b.index : b.count - a.count))
      .slice(0, limit);
  }

  function parseList(text) {
    return String(text || "")
      .split(/\r?\n/)
      .map((line) => line.trim())
      .filter(Boolean);
  }

  function titleCaseName(value) {
    return String(value || "")
      .trim()
      .split(/\s+/)
      .map((part) => {
        if (!part) {
          return "";
        }
        const lower = part.toLowerCase();
        return lower.charAt(0).toUpperCase() + lower.slice(1);
      })
      .join(" ");
  }

  function extractInlineCategory(text, fallback) {
    const raw = String(text || "");
    const match = raw.match(/^\s*\[(Tecniche|Attitudinali|Sociali)\]\s*/i);
    if (!match) {
      return { category: fallback, question: raw.trim() };
    }
    const lowered = match[1].toLowerCase();
    const category = lowered.startsWith("tec")
      ? "Tecniche"
      : lowered.startsWith("att")
        ? "Attitudinali"
        : "Sociali";
    const question = raw.slice(match[0].length).trim();
    return { category, question: question || raw.trim() };
  }

  function parseTeamweaveQuestions(text, categories) {
    const lines = parseList(text);
    const pos = [];
    const neg = [];
    lines.forEach((line, index) => {
      const current = line.trim();
      if (!current) {
        return;
      }
      const pairIndex = Math.floor(index / 2);
      const category = categories[pairIndex] || "Tecniche";
      const question = `[${category}] ${current}`;
      if (index % 2 === 0) {
        pos.push(question);
      } else {
        neg.push(question);
      }
    });
    return { pos, neg };
  }

  function buildTeamweaveFormScript(players, questions, options) {
    const { title, limit } = options;
    const formTitle = title || "Test TeamWeave";
    const description = buildTeamweaveDescription(limit);
    const lines = [
      "function buildTeamWeaveForm() {",
      `  var form = FormApp.create("${escapeQuotes(formTitle)}");`,
      `  form.setDescription("${escapeQuotes(description)}");`,
      `  var players = [${players.map((name) => `"${escapeQuotes(name)}"`).join(", ")}];`,
      "  var nameItem = form.addListItem();",
      "  nameItem.setTitle(\"Seleziona il tuo nome\").setChoiceValues(players).setRequired(true);"
    ];

    const max = Math.max(questions.pos.length, questions.neg.length);
    for (let i = 0; i < max; i += 1) {
      if (questions.pos[i]) {
        lines.push("  var item = form.addCheckboxItem();");
        lines.push(`  item.setTitle("${escapeQuotes(questions.pos[i])}").setChoiceValues(players).setRequired(false);`);
        lines.push(`  item.setValidation(FormApp.createCheckboxValidation().requireSelectAtMost(${limit}).build());`);
      }
      if (questions.neg[i]) {
        lines.push("  var item = form.addCheckboxItem();");
        lines.push(`  item.setTitle("${escapeQuotes(questions.neg[i])}").setChoiceValues(players).setRequired(false);`);
        lines.push(`  item.setValidation(FormApp.createCheckboxValidation().requireSelectAtMost(${limit}).build());`);
      }
    }

    lines.push("  Logger.log(\"Form creato: \" + form.getEditUrl());");
    lines.push("}");
    return lines.join("\n");
  }

  function buildTeamweaveDescription(limit) {
    const max = Number.isFinite(limit) ? limit : 3;
    return [
      "Questo questionario serve a capire meglio le relazioni, la comunicazione e la coesione all’interno della squadra. Le tue risposte aiuteranno l’allenatore a conoscere il gruppo e a migliorare il clima di squadra, l’organizzazione e la collaborazione tra compagne.",
      "",
      "• Non ci sono risposte giuste o sbagliate: rispondi con sincerità.",
      "• Nessuno oltre all’allenatore leggerà le risposte, e non verranno mai condivise con la squadra.",
      "• Non si può rispondere con “tutte”: scegli le migliori " + max + " (o le prime " + max + " che ti vengono in mente).",
      "• Non vi preoccupate di escludere qualcuno: mettete le prime " + max + " persone che vi vengono in mente.",
      "• Potete mettere da 0 a " + max + " risposte. Nelle domande positive è importante sforzarsi di mettere " + max + " risposte (a meno che proprio non ci siano).",
      "• Siate oggettive nelle domande puramente tecniche (es. “chi sceglieresti per fare una squadra forte”).",
      "• Nessuno saprà le vostre risposte oltre all’allenatore: siate sincere.",
      "• Non ha ovviamente senso votare dei non ricevitori su una domanda di ricezione, eccetto rari casi, così come non ha ovviamente senso votare i liberi su domande di battuta o attacco",
      "• Non potete auto-votarvi."
    ].join("\n");
  }

  async function initializeDefaultQuestionSets() {
    populateQuestionSetSelect(DEFAULT_QUESTION_SETS);
    await discoverQuestionSets();
    const preferredUrl = getStoredQuestionSetChoice() || DEFAULT_QUESTION_SETS[0]?.url;
    if (preferredUrl) {
      await loadQuestionSetFromUrl(preferredUrl, { silent: true, persistChoice: false });
    }
  }

  async function discoverQuestionSets() {
    try {
      const response = await fetch(QUESTION_SETS_DIR, { cache: "no-store" });
      if (!response.ok) {
        return;
      }
      const html = await response.text();
      const discovered = extractQuestionSetLinks(html);
      if (discovered.length) {
        populateQuestionSetSelect(discovered);
      }
    } catch (error) {
      return;
    }
  }

  function extractQuestionSetLinks(html) {
    const parser = new DOMParser();
    const doc = parser.parseFromString(html, "text/html");
    const baseUrl = new URL(QUESTION_SETS_DIR, location.href);
    const discovered = Array.from(doc.querySelectorAll("a[href]"))
      .map((link) => link.getAttribute("href") || "")
      .filter((href) => href.toLowerCase().endsWith(".txt"))
      .map((href) => {
        const url = new URL(href, baseUrl);
        const fileName = decodeURIComponent(url.pathname.split("/").pop() || href);
        return {
          name: fileName.replace(/\.txt$/i, ""),
          url: `${QUESTION_SETS_DIR}${encodeURIComponent(fileName)}`
        };
      });
    const byUrl = new Map();
    DEFAULT_QUESTION_SETS.concat(discovered).forEach((set) => {
      byUrl.set(normalizeQuestionSetUrl(set.url), set);
    });
    return Array.from(byUrl.values()).sort((a, b) => a.name.localeCompare(b.name, "it"));
  }

  function normalizeQuestionSetUrl(url) {
    try {
      const parsed = new URL(url, location.href);
      return decodeURIComponent(parsed.pathname).toLowerCase();
    } catch (error) {
      return String(url || "").replace(/%20/g, " ").toLowerCase();
    }
  }

  function populateQuestionSetSelect(sets) {
    if (!twQuestionSetSelect) {
      return;
    }
    const selected = twQuestionSetSelect.value || getStoredQuestionSetChoice() || DEFAULT_QUESTION_SETS[0]?.url || "";
    twQuestionSetSelect.textContent = "";
    sets.forEach((set) => {
      const option = document.createElement("option");
      option.value = set.url;
      option.textContent = set.name;
      twQuestionSetSelect.appendChild(option);
    });
    if (sets.some((set) => set.url === selected)) {
      twQuestionSetSelect.value = selected;
    } else if (sets[0]) {
      twQuestionSetSelect.value = sets[0].url;
    }
  }

  function getStoredQuestionSetChoice() {
    try {
      return localStorage.getItem(QUESTION_SET_CHOICE_KEY);
    } catch (error) {
      return null;
    }
  }

  function saveQuestionSetChoice(url) {
    try {
      localStorage.setItem(QUESTION_SET_CHOICE_KEY, url);
    } catch (error) {
      return;
    }
  }

  function getQuestionSetName(url) {
    const option = Array.from(twQuestionSetSelect?.options || []).find((entry) => entry.value === url);
    if (option) {
      return option.textContent || url;
    }
    const fallback = DEFAULT_QUESTION_SETS.find((entry) => entry.url === url);
    return fallback?.name || decodeURIComponent(url.split("/").pop() || "Set domande").replace(/\.txt$/i, "");
  }

  async function loadQuestionSetFromUrl(url, options = {}) {
    const { silent = false, persistChoice = true } = options;
    try {
      const response = await fetch(url, { cache: "no-store" });
      if (!response.ok) {
        throw new Error("Set domande non trovato.");
      }
      const text = await response.text();
      applyQuestionSetText(text, getQuestionSetName(url));
      if (persistChoice) {
        saveQuestionSetChoice(url);
      }
      if (!silent) {
        setGeneratorStatus(`Set domande caricato: ${getQuestionSetName(url)}.`);
      }
      return true;
    } catch (error) {
      if (!silent) {
        setGeneratorStatus(error.message || "Impossibile caricare il set domande.", true);
      }
      return false;
    }
  }

  function applyQuestionSetText(text, name) {
    const lines = parseList(text);
    if (!lines.length) {
      throw new Error("File domande vuoto.");
    }
    twFormQuestions.value = lines.join("\n");
    twFormQuestions.dispatchEvent(new Event("input"));
    setGeneratorStatus(`${name || "Set domande"}: ${lines.length} domande caricate.`);
  }

  function setGeneratorStatus(message, isError) {
    if (!twQuestionSetStatus) {
      return;
    }
    twQuestionSetStatus.textContent = message;
    twQuestionSetStatus.classList.toggle("error", Boolean(isError));
  }

  function initTeamweaveFormGenerator() {
    if (!twFormTitle || !twFormPlayers || !twFormQuestions) {
      return;
    }

    function getCategorySelections() {
      if (!twFormCategories) {
        return [];
      }
      const selections = [];
      const rows = Array.from(twFormCategories.querySelectorAll(".tw-category-row"));
      rows.forEach((row) => {
        const checked = row.querySelector("input[type=\"radio\"]:checked");
        if (checked) {
          selections.push(checked.value);
        }
      });
      return selections;
    }

    function renderCategorySelectors() {
      if (!twFormCategories) {
        return;
      }
      const lines = parseList(twFormQuestions.value);
      const pairCount = Math.ceil(lines.length / 2);
      const prev = getCategorySelections();
      const detected = [];
      for (let i = 0; i < pairCount; i += 1) {
        const first = extractInlineCategory(lines[i * 2] || "", null);
        const second = extractInlineCategory(lines[i * 2 + 1] || "", null);
        detected.push(first.category || second.category || null);
      }
      twFormCategories.innerHTML = "";
      for (let i = 0; i < pairCount; i += 1) {
        const row = document.createElement("div");
        row.className = "tw-category-row";
        const label = document.createElement("span");
        label.className = "tw-category-label";
        const first = lines[i * 2] || "";
        const second = lines[i * 2 + 1] || "";
        if (second) {
          label.innerHTML = `<strong>${escapeHtml(first)}</strong><span class="tw-category-sep"> / </span>${escapeHtml(second)}`;
        } else {
          label.textContent = first || `Domanda ${i * 2 + 1}`;
        }
        row.appendChild(label);

        const options = document.createElement("div");
        options.className = "tw-category-options";
        ["Tecniche", "Attitudinali", "Sociali"].forEach((value) => {
          const radioLabel = document.createElement("label");
          radioLabel.className = "tw-category-option";
          const input = document.createElement("input");
          input.type = "radio";
          input.name = `tw-cat-${i}`;
          input.value = value;
          const preferred = prev[i] || detected[i] || "Tecniche";
          if (preferred === value) {
            input.checked = true;
          }
          radioLabel.appendChild(input);
          radioLabel.appendChild(document.createTextNode(value));
          options.appendChild(radioLabel);
        });
        row.appendChild(options);
        twFormCategories.appendChild(row);
      }
    }

    function renderPreview(questions) {
      const items = [];
      questions.pos.forEach((q) => items.push(`✅ ${q}`));
      questions.neg.forEach((q) => items.push(`❌ ${q}`));
      if (!items.length) {
        twFormPreview.innerHTML = "<p class=\"note\">Nessuna domanda rilevata.</p>";
        return;
      }
      twFormPreview.innerHTML = items.map((q) => `<div class="question">${escapeHtml(q)}</div>`).join("");
    }

    function convert() {
      const players = parseList(twFormPlayers.value).map(titleCaseName).filter(Boolean);
      if (!players.length) {
        twFormOutput.textContent = "Inserisci almeno una giocatrice.";
        twFormPreview.innerHTML = "";
        return;
      }
      const lines = parseList(twFormQuestions.value);
      if (lines.length % 2 !== 0) {
        twFormOutput.textContent = "Le domande devono essere in numero pari (positiva + negativa).";
        twFormPreview.innerHTML = "";
        return;
      }
      const limit = Number(twFormLimit?.value) || 1;
      const categories = getCategorySelections();
      const questions = parseTeamweaveQuestions(
        lines.map((line) => extractInlineCategory(line, "Tecniche").question).join("\n"),
        categories
      );
      latestTeamweaveScript = buildTeamweaveFormScript(players, questions, {
        title: twFormTitle.value,
        limit
      });
      twFormOutput.textContent = latestTeamweaveScript;
      renderPreview(questions);
    }

    function copyScript() {
      if (!latestTeamweaveScript) {
        convert();
      }
      if (!latestTeamweaveScript) {
        return;
      }
      navigator.clipboard?.writeText(latestTeamweaveScript).then(() => {
        twFormOutput.textContent = `${latestTeamweaveScript}\n// Copiato negli appunti.`;
      }).catch(() => {
        twFormOutput.textContent = `${latestTeamweaveScript}\n// Copia non riuscita.`;
      });
    }

    function downloadScript() {
      if (!latestTeamweaveScript) {
        convert();
      }
      if (!latestTeamweaveScript) {
        return;
      }
      const blob = new Blob([latestTeamweaveScript], { type: "text/plain" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "teamweave-form.gs";
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
    }

    twFormQuestions.addEventListener("input", renderCategorySelectors);
    renderCategorySelectors();
    initializeDefaultQuestionSets();

    twFormConvert?.addEventListener("click", convert);
    twFormCopy?.addEventListener("click", copyScript);
    twFormDownload?.addEventListener("click", downloadScript);
    twQuestionSetLoad?.addEventListener("click", async () => {
      const selectedUrl = twQuestionSetSelect?.value;
      if (!selectedUrl) {
        setGeneratorStatus("Nessun set domande disponibile.", true);
        return;
      }
      await loadQuestionSetFromUrl(selectedUrl, { silent: false, persistChoice: true });
    });
    twQuestionSetSelect?.addEventListener("change", async () => {
      const selectedUrl = twQuestionSetSelect.value;
      if (selectedUrl) {
        await loadQuestionSetFromUrl(selectedUrl, { silent: false, persistChoice: true });
      }
    });
    twQuestionFileInput?.addEventListener("change", async (event) => {
      const [file] = Array.from(event.target.files || []);
      if (!file) {
        return;
      }
      try {
        const text = await readFile(file);
        applyQuestionSetText(text, file.name);
      } catch (error) {
        setGeneratorStatus(error.message || "Impossibile leggere il file domande.", true);
      } finally {
        event.target.value = "";
      }
    });
    twFormDownloadQuestions?.addEventListener("click", () => {
      const lines = parseList(twFormQuestions.value);
      if (!lines.length) {
        twFormOutput.textContent = "Inserisci almeno una domanda.";
        return;
      }
      const categories = getCategorySelections();
      const tagged = lines.map((line, index) => {
        const pairIndex = Math.floor(index / 2);
        const category = categories[pairIndex] || "Tecniche";
        const cleaned = extractInlineCategory(line, category).question;
        return `[${category}] ${cleaned}`;
      }).join("\n");
      const blob = new Blob([tagged], { type: "text/plain" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "teamweave-domande.txt";
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
    });
  }

  function buildResponsesData(analysis) {
    const nameIndex = findNameColumn(analysis.headers);
    const firstQuestionIndex = nameIndex + 1;
    const data = [];

    analysis.rows.forEach((row) => {
      const name = row[nameIndex] || "Senza nome";
      const groups = [];
      const counts = { positive: 0, negative: 0 };

      const grouped = {
        Tecniche: [],
        Attitudinali: [],
        Sociali: [],
        Altro: []
      };

      analysis.questionMeta.forEach((meta, idx) => {
        const answer = row[firstQuestionIndex + idx] || "";
        const category = meta.category || "Altro";
        const sentiment = meta.positive ? "positive" : "negative";
        grouped[category].push({ question: meta.question, answer, sentiment });
        if (meta.positive) {
          counts.positive += answer ? 1 : 0;
        } else {
          counts.negative += answer ? 1 : 0;
        }
      });

      Object.keys(grouped).forEach((category) => {
        const items = grouped[category];
        if (!items.length) {
          return;
        }
        groups.push({
          title: category,
          count: items.length,
          items
        });
      });

      data.push({
        name,
        groups,
        counts
      });
    });

    return data;
  }

  function renderNetworkSection({ title, note, names, matrix, strengthMatrix, nodePalette, edgePalette, toggleId, nodeColors, nodeGroups }) {
    const section = document.createElement("div");
    const heading = document.createElement("h2");
    heading.textContent = title;
    section.appendChild(heading);

    const noteEl = document.createElement("p");
    noteEl.className = "note";
    noteEl.textContent = note;
    section.appendChild(noteEl);

    const controls = document.createElement("div");
    controls.className = "note";
    const label = document.createElement("label");
    label.style.display = "inline-flex";
    label.style.gap = "0.5rem";
    label.style.alignItems = "center";
    const toggle = document.createElement("input");
    toggle.type = "checkbox";
    toggle.checked = true;
    if (toggleId) toggle.id = toggleId;
    const text = document.createElement("span");
    text.textContent = "Colora i legami in base alla forza";
    label.appendChild(toggle);
    label.appendChild(text);
    controls.appendChild(label);
    section.appendChild(controls);

    const legendStats = getNetworkLegendStats(names, matrix, strengthMatrix);
    const legend = document.createElement("div");
    legend.className = "network-legend";
    const nodeLegend = document.createElement("div");
    nodeLegend.className = "legend-row";
    nodeLegend.innerHTML = `<span>Nodi</span><div class="legend-bar" style="background: linear-gradient(90deg, ${nodePalette[0]}, ${nodePalette[1]}, ${nodePalette[2]});"></div><span class="legend-range">${legendStats.minDegree} → ${legendStats.maxDegree}</span>`;
    const edgeLegend = document.createElement("div");
    edgeLegend.className = "legend-row";
    edgeLegend.innerHTML = `<span>Archi</span><div class="legend-bar" style="background: linear-gradient(90deg, ${edgePalette[0]}, ${edgePalette[1]});"></div><span class="legend-range">${legendStats.minStrength} → ${legendStats.maxStrength}</span>`;
    legend.appendChild(nodeLegend);
    legend.appendChild(edgeLegend);
    section.appendChild(legend);

    const network = document.createElement("div");
    network.className = "network";

    const canvas = document.createElement("canvas");
    canvas.width = 900;
    canvas.height = 520;
    network.appendChild(canvas);

    section.appendChild(network);
    initNetwork(
      canvas,
      names,
      matrix,
      strengthMatrix,
      toggle,
      {
        nodePalette,
        edgePalette,
        nodeColors,
        nodeGroups
      }
    );

    const state = canvas._networkState;
    const playerLabel = document.createElement("label");
    playerLabel.textContent = "Giocatrice ";
    const playerSelect = document.createElement("select");
    playerSelect.add(new Option("Tutta la squadra", ""));
    names.forEach((name, index) => playerSelect.add(new Option(name, String(index))));
    playerLabel.appendChild(playerSelect);
    const filterLabel = document.createElement("label");
    filterLabel.textContent = "Forza minima dei legami ";
    const filter = document.createElement("input");
    filter.type = "range";
    filter.min = "0";
    filter.max = String(Math.max(0, state.strengthRange.max));
    filter.step = "any";
    filter.value = "0";
    const output = document.createElement("output");
    filterLabel.append(filter, output);
    const reset = document.createElement("button");
    reset.type = "button";
    reset.textContent = "Ripristina vista";
    controls.className = "network-controls";
    controls.append(playerLabel, filterLabel, reset);
    const details = document.createElement("p");
    details.className = "note network-details";
    details.setAttribute("aria-live", "polite");
    section.appendChild(details);
    canvas.setAttribute("aria-label", "Grafo delle relazioni. Usa l’elenco Giocatrice per selezionare anche da tastiera.");
    state.onSelectionChange = () => {
      playerSelect.value = state.selectedIndex === null ? "" : String(state.selectedIndex);
      output.textContent = formatNumber(state.minStrength);
      const visible = state.edges.filter((_, index) => state.strengths[index] >= state.minStrength);
      const links = visible.filter(([a, b]) => a === state.selectedIndex || b === state.selectedIndex);
      details.textContent = state.selectedIndex === null
        ? `${visible.length} di ${state.edges.length} legami visibili. Clicca una giocatrice per evidenziare i suoi collegamenti; trascinala per spostarla.`
        : `${names[state.selectedIndex]} · ${links.length} collegamenti visibili: ${links.map(([a, b]) => names[a === state.selectedIndex ? b : a]).join(", ") || "nessuno"}. Clicca sullo sfondo per tornare alla squadra.`;
      drawNetwork(canvas.getContext("2d"), state);
    };
    playerSelect.addEventListener("change", () => {
      state.selectedIndex = playerSelect.value === "" ? null : Number(playerSelect.value);
      state.onSelectionChange();
    });
    filter.addEventListener("input", () => {
      state.minStrength = Number(filter.value);
      state.onSelectionChange();
    });
    reset.addEventListener("click", () => {
      state.selectedIndex = null;
      state.minStrength = 0;
      filter.value = "0";
      layoutGraph(state.nodes, state.edges, state.width, state.height);
      state.onSelectionChange();
    });
    state.onSelectionChange();
    return section;
  }

  function initNetwork(canvas, names, matrix, strengthMatrix, toggleEl, config) {
    const ctx = canvas.getContext("2d");
    const width = canvas.width;
    const height = canvas.height;

    const state = createNetworkState(names, matrix, strengthMatrix, width, height, config);
    canvas._networkState = state;
    drawNetwork(ctx, state);
    attachNetworkHandlers(canvas);
    attachNetworkToggle(canvas, toggleEl);
    // Match the drawing surface to the displayed size. CSS resizing alone
    // stretches circles or shrinks names, especially in comparisons and on phones.
    if (typeof ResizeObserver === "function") {
      const observer = new ResizeObserver(entries => {
        if (!canvas.isConnected) { observer.disconnect(); return; }
        const { width: nextWidth, height: nextHeight } = entries[0].contentRect;
        if (nextWidth <= 0 || nextHeight <= 0) return;
        const ratio = window.devicePixelRatio || 1;
        const sizeChanged = Math.abs(state.width - nextWidth) > 1 || Math.abs(state.height - nextHeight) > 1;
        state.width = nextWidth;
        state.height = nextHeight;
        if (sizeChanged) layoutGraph(state.nodes, state.edges, nextWidth, nextHeight);
        canvas.width = Math.round(nextWidth * ratio);
        canvas.height = Math.round(nextHeight * ratio);
        ctx.setTransform(ratio, 0, 0, ratio, 0, 0);
        drawNetwork(ctx, state);
      });
      observer.observe(canvas);
    }
  }

  function getNetworkLegendStats(names, matrix, strengthMatrix) {
    const edges = [];
    const strengths = [];
    for (let i = 0; i < matrix.length; i += 1) {
      for (let j = i + 1; j < matrix.length; j += 1) {
        if (matrix[i][j] > 0) {
          edges.push([i, j]);
          strengths.push(strengthMatrix?.[i]?.[j] || 0);
        }
      }
    }
    const nodeWeights = sumRows(matrix);
    const minDegree = nodeWeights.length ? Math.min(...nodeWeights) : 0;
    const maxDegree = nodeWeights.length ? Math.max(...nodeWeights) : 0;
    const strengthRange = minMaxArray(strengths);
    return {
      minDegree,
      maxDegree,
      minStrength: formatNumber(strengthRange.min),
      maxStrength: formatNumber(strengthRange.max)
    };
  }

  function createNetworkState(names, matrix, strengthMatrix, width, height, config) {
    const nodes = names.map((name) => ({ name, x: 0, y: 0 }));
    const edges = [];
    const strengths = [];
    for (let i = 0; i < matrix.length; i += 1) {
      for (let j = i + 1; j < matrix.length; j += 1) {
        if (matrix[i][j] > 0) {
          edges.push([i, j]);
          strengths.push(strengthMatrix?.[i]?.[j] || 0);
        }
      }
    }

    layoutGraph(nodes, edges, width, height);

    const nodeWeights = sumRows(matrix);
    const maxWeight = Math.max(...nodeWeights, 1);

    const strengthRange = minMaxArray(strengths);
    return {
      nodes,
      edges,
      strengths,
      strengthRange,
      nodeWeights,
      maxWeight,
      width,
      height,
      dragIndex: null,
      selectedIndex: null,
      minStrength: 0,
      showStrength: true,
      nodeColors: config?.nodeColors,
      nodeGroups: config?.nodeGroups,
      nodePalette: config?.nodePalette || PALETTE.network,
      edgePalette: config?.edgePalette || ["#d5d8dc", "#1a9850"]
    };
  }

  function drawNetwork(ctx, state) {
    const { nodes, edges, nodeWeights, maxWeight, width, height, strengths, strengthRange, showStrength, nodePalette, edgePalette } = state;
    ctx.clearRect(0, 0, width, height);
    ctx.lineWidth = 1.2;

    const neighbors = new Set([state.selectedIndex]);
    edges.forEach(([i, j], idx) => {
      if (strengths[idx] >= state.minStrength && (i === state.selectedIndex || j === state.selectedIndex)) {
        neighbors.add(i);
        neighbors.add(j);
      }
    });
    edges.forEach(([i, j], idx) => {
      if (strengths[idx] < state.minStrength) return;
      const focused = state.selectedIndex === null || i === state.selectedIndex || j === state.selectedIndex;
      ctx.globalAlpha = focused ? 1 : 0.08;
      ctx.lineWidth = state.selectedIndex !== null && focused ? 3 : 1.2;
      if (showStrength) {
        const value = strengths[idx] || 0;
        const t = strengthRange.min === strengthRange.max ? 0 : (value - strengthRange.min) / (strengthRange.max - strengthRange.min);
        ctx.strokeStyle = interpolateBi(edgePalette, t);
      } else {
        ctx.strokeStyle = "rgba(0, 0, 0, 0.2)";
      }
      if (state.edgeDeltas?.[idx]) {
        ctx.strokeStyle = state.edgeDeltas[idx] > 0 ? "#1769aa" : "#c06511";
        ctx.lineWidth = 3.5;
      }
      ctx.beginPath();
      ctx.moveTo(nodes[i].x, nodes[i].y);
      ctx.lineTo(nodes[j].x, nodes[j].y);
      ctx.stroke();
    });

    nodes.forEach((node, idx) => {
      const focused = state.selectedIndex === null || neighbors.has(idx);
      ctx.globalAlpha = focused ? 1 : 0.18;
      ctx.filter = focused ? "none" : "blur(2px)";
      const weight = nodeWeights[idx] || 0;
      const radius = 8 + (weight / maxWeight) * 16;
      const t = maxWeight === 0 ? 0 : weight / maxWeight;
      const color = state.nodeColors?.[idx] || interpolateTri(nodePalette, t);

      ctx.beginPath();
      ctx.fillStyle = color;
      ctx.strokeStyle = "#111";
      ctx.lineWidth = idx === state.selectedIndex ? 4 : 1.2;
      ctx.arc(node.x, node.y, radius, 0, Math.PI * 2);
      ctx.fill();
      ctx.stroke();

      ctx.fillStyle = "#1c201a";
      ctx.font = "12px Trebuchet MS";
      ctx.textAlign = "center";
      const group = state.nodeGroups?.[idx];
      const label = group == null ? node.name : `${node.name} · C${group + 1}`;
      ctx.fillText(label, node.x, node.y - radius - 6);
    });
    ctx.globalAlpha = 1;
    ctx.filter = "none";
  }

  function attachNetworkHandlers(canvas) {
    const state = canvas._networkState;
    if (!state || canvas._networkHandlersAttached) {
      return;
    }
    canvas._networkHandlersAttached = true;
    const ctx = canvas.getContext("2d");

    const getPointer = (event) => {
      const rect = canvas.getBoundingClientRect();
      return {
        x: ((event.clientX - rect.left) / rect.width) * state.width,
        y: ((event.clientY - rect.top) / rect.height) * state.height
      };
    };

    const findNodeAt = (x, y) => {
      for (let i = state.nodes.length - 1; i >= 0; i -= 1) {
        const node = state.nodes[i];
        const degree = state.nodeWeights[i];
        const radius = 8 + (degree / state.maxWeight) * 16;
        const dist = Math.hypot(node.x - x, node.y - y);
        if (dist <= radius + 6) {
          return i;
        }
      }
      return null;
    };

    const onDown = (event) => {
      const { x, y } = getPointer(event);
      const idx = findNodeAt(x, y);
      state.pointerStart = { x, y, idx };
      state.pointerMoved = false;
      canvas.setPointerCapture(event.pointerId);
      if (idx !== null) {
        state.dragIndex = idx;
        state.dragOffset = { x: state.nodes[idx].x - x, y: state.nodes[idx].y - y };
      }
    };

    const onMove = (event) => {
      if (state.dragIndex === null) {
        return;
      }
      const { x, y } = getPointer(event);
      if (Math.hypot(x - state.pointerStart.x, y - state.pointerStart.y) > 5) state.pointerMoved = true;
      const node = state.nodes[state.dragIndex];
      node.x = Math.min(state.width - 20, Math.max(20, x + state.dragOffset.x));
      node.y = Math.min(state.height - 20, Math.max(20, y + state.dragOffset.y));
      drawNetwork(ctx, state);
    };

    const onUp = (event) => {
      if (event.type !== "pointercancel" && state.pointerStart && !state.pointerMoved) {
        const idx = state.pointerStart.idx;
        state.selectedIndex = state.selectedIndex === idx ? null : idx;
        state.onSelectionChange?.();
      }
      state.dragIndex = null;
      state.pointerStart = null;
    };

    canvas.addEventListener("pointerdown", onDown);
    canvas.addEventListener("pointermove", onMove);
    canvas.addEventListener("pointerup", onUp);
    canvas.addEventListener("pointercancel", onUp);
  }

  function attachNetworkToggle(canvas, toggleEl) {
    const state = canvas._networkState;
    if (!state || !toggleEl) {
      return;
    }
    toggleEl.addEventListener("change", () => {
      state.showStrength = toggleEl.checked;
      const ctx = canvas.getContext("2d");
      drawNetwork(ctx, state);
    });
  }

  function layoutGraph(nodes, edges, width, height) {
    const n = nodes.length;
    const centerX = width / 2;
    const centerY = height / 2;
    const radius = Math.min(width, height) / 3;

    nodes.forEach((node, idx) => {
      const angle = (Math.PI * 2 * idx) / n;
      node.x = centerX + Math.cos(angle) * radius;
      node.y = centerY + Math.sin(angle) * radius;
    });

    const area = width * height;
    const k = Math.sqrt(area / n);

    for (let step = 0; step < 250; step += 1) {
      const disp = nodes.map(() => ({ x: 0, y: 0 }));

      for (let i = 0; i < n; i += 1) {
        for (let j = i + 1; j < n; j += 1) {
          const dx = nodes[i].x - nodes[j].x;
          const dy = nodes[i].y - nodes[j].y;
          const dist = Math.hypot(dx, dy) || 0.001;
          const force = (k * k) / dist;
          const offsetX = (dx / dist) * force;
          const offsetY = (dy / dist) * force;
          disp[i].x += offsetX;
          disp[i].y += offsetY;
          disp[j].x -= offsetX;
          disp[j].y -= offsetY;
        }
      }

      edges.forEach(([i, j]) => {
        const dx = nodes[i].x - nodes[j].x;
        const dy = nodes[i].y - nodes[j].y;
        const dist = Math.hypot(dx, dy) || 0.001;
        const force = (dist * dist) / k;
        const offsetX = (dx / dist) * force;
        const offsetY = (dy / dist) * force;
        disp[i].x -= offsetX;
        disp[i].y -= offsetY;
        disp[j].x += offsetX;
        disp[j].y += offsetY;
      });

      nodes.forEach((node, idx) => {
        node.x = Math.min(width - 40, Math.max(40, node.x + disp[idx].x * 0.02));
        node.y = Math.min(height - 40, Math.max(40, node.y + disp[idx].y * 0.02));
      });
    }
  }

  function countReciprociPairs(matrix) {
    let count = 0;
    for (let i = 0; i < matrix.length; i += 1) {
      for (let j = i + 1; j < matrix.length; j += 1) {
        if (matrix[i][j] > 0) {
          count += 1;
        }
      }
    }
    return count;
  }

  function formatNumber(value) {
    if (!Number.isFinite(value)) {
      return "0";
    }
    return value % 1 === 0 ? value.toString() : value.toFixed(2);
  }

  function formatPercent(value) {
    if (!Number.isFinite(value)) {
      return "0%";
    }
    const percent = value * 100;
    const formatted = percent % 1 === 0 ? percent.toString() : percent.toFixed(1);
    return `${formatted}%`;
  }

  function downloadCsv(csv) {
    const blob = new Blob([csv], { type: "text/csv;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = "teamweave-data.csv";
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
  }

  function downloadHtml(html, name) {
    const safeName = (name || "teamweave-analisi").replace(/[^a-z0-9-_]+/gi, "-").toLowerCase();
    const blob = new Blob([html], { type: "text/html;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = `${safeName || "teamweave-analisi"}.html`;
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
  }

  function base64UrlEncode(text) {
    const bytes = new TextEncoder().encode(text);
    let binary = "";
    bytes.forEach((b) => {
      binary += String.fromCharCode(b);
    });
    const base64 = btoa(binary);
    return base64.replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
  }

  function base64UrlEncodeBytes(bytes) {
    let binary = "";
    bytes.forEach((b) => {
      binary += String.fromCharCode(b);
    });
    const base64 = btoa(binary);
    return base64.replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
  }

  function base64UrlDecode(text) {
    try {
      const base64 = text.replace(/-/g, "+").replace(/_/g, "/");
      const padded = base64.padEnd(base64.length + (4 - (base64.length % 4)) % 4, "=");
      const binary = atob(padded);
      const bytes = Uint8Array.from(binary, (char) => char.charCodeAt(0));
      return new TextDecoder().decode(bytes);
    } catch (error) {
      setStatus("Link dati non valido.", true);
      return null;
    }
  }

  function base64UrlDecodeBytes(text) {
    try {
      const base64 = text.replace(/-/g, "+").replace(/_/g, "/");
      const padded = base64.padEnd(base64.length + (4 - (base64.length % 4)) % 4, "=");
      const binary = atob(padded);
      return Uint8Array.from(binary, (char) => char.charCodeAt(0));
    } catch (error) {
      return null;
    }
  }

  function packCsvForLink(text) {
    const { headers, rows } = parseCsv(text);
    const nameIndex = findNameColumn(headers);
    const names = [];
    const nameMap = new Map();

    const addName = (raw) => {
      const normalized = normalizeName(raw || "");
      if (!normalized) {
        return;
      }
      if (!nameMap.has(normalized)) {
        nameMap.set(normalized, names.length);
        names.push(raw.trim());
      }
    };

    rows.forEach((row) => {
      addName(row[nameIndex] || "");
    });

    rows.forEach((row) => {
      headers.forEach((_, idx) => {
        if (idx === nameIndex) {
          return;
        }
        splitNames(row[idx] || "").forEach(addName);
      });
    });

    const bytes = [];
    bytes.push(1);
    writeVarint(headers.length, bytes);
    headers.forEach((header) => writeString(header, bytes));
    writeVarint(nameIndex, bytes);
    writeVarint(names.length, bytes);
    names.forEach((name) => writeString(name, bytes));
    writeVarint(rows.length, bytes);

    const questionCount = headers.length - 1;
    rows.forEach((row) => {
      const chooserKey = normalizeName(row[nameIndex] || "");
      const chooserIndex = nameMap.has(chooserKey) ? nameMap.get(chooserKey) : names.length;
      writeVarint(chooserIndex, bytes);
      let answersWritten = 0;
      headers.forEach((_, idx) => {
        if (idx === nameIndex) {
          return;
        }
        const picks = splitNames(row[idx] || "");
        const indices = picks
          .map((pick) => nameMap.get(normalizeName(pick)))
          .filter((value) => Number.isInteger(value));
        writeVarint(indices.length, bytes);
        indices.forEach((value) => writeVarint(value, bytes));
        answersWritten += 1;
      });
      if (answersWritten < questionCount) {
        for (let i = answersWritten; i < questionCount; i += 1) {
          writeVarint(0, bytes);
        }
      }
    });

    return new Uint8Array(bytes);
  }

  function decodePackedCsv(payload) {
    if (!payload) {
      return null;
    }
    if (!payload.startsWith("pack:")) {
      return payload;
    }
    try {
      return unpackCsvFromLink(payload.slice(5));
    } catch (error) {
      setStatus("Link dati non valido.", true);
      return null;
    }
  }

  function unpackCsvFromLink(payload) {
    const data = JSON.parse(payload);
    if (!data || data.v !== 1 || !Array.isArray(data.headers)) {
      throw new Error("Formato link non valido.");
    }
    const headers = data.headers;
    const nameIndex = data.nameIndex;
    const names = data.names || [];
    const rows = data.rows || [];

    const lines = [];
    lines.push(headers.map(escapeCsvCell).join(","));
    rows.forEach((row) => {
      const chooserIndex = row[0];
      const answers = Array.isArray(row[1]) ? row[1] : [];
      const cells = Array(headers.length).fill("");
      if (Number.isInteger(chooserIndex) && names[chooserIndex]) {
        cells[nameIndex] = names[chooserIndex];
      }
      let answerIndex = 0;
      for (let i = 0; i < headers.length; i += 1) {
        if (i === nameIndex) {
          continue;
        }
        const indices = answers[answerIndex] || [];
        const picks = indices
          .map((idx) => names[idx])
          .filter(Boolean);
        cells[i] = picks.join(", ");
        answerIndex += 1;
      }
      lines.push(cells.map(escapeCsvCell).join(","));
    });
    return lines.join("\n");
  }

  function escapeCsvCell(value) {
    const safe = value == null ? "" : String(value);
    const escaped = safe.replace(/"/g, '""');
    if (/[",\n\r]/.test(escaped)) {
      return `"${escaped}"`;
    }
    return escaped;
  }

  function unpackCsvFromBinary(bytes) {
    if (!bytes || !bytes.length) {
      return null;
    }
    let offset = 0;
    const version = bytes[offset];
    offset += 1;
    if (version !== 1) {
      throw new Error("Formato link non supportato.");
    }

    const headerResult = readListOfStrings(bytes, offset);
    const headers = headerResult.value;
    offset = headerResult.offset;

    const nameIndexResult = readVarint(bytes, offset);
    const nameIndex = nameIndexResult.value;
    offset = nameIndexResult.offset;

    const namesResult = readListOfStrings(bytes, offset);
    const names = namesResult.value;
    offset = namesResult.offset;

    const rowCountResult = readVarint(bytes, offset);
    const rowCount = rowCountResult.value;
    offset = rowCountResult.offset;

    const questionCount = Math.max(headers.length - 1, 0);
    const lines = [];
    lines.push(headers.map(escapeCsvCell).join(","));

    for (let r = 0; r < rowCount; r += 1) {
      const chooserResult = readVarint(bytes, offset);
      const chooserIndex = chooserResult.value;
      offset = chooserResult.offset;

      const answers = [];
      for (let q = 0; q < questionCount; q += 1) {
        const countResult = readVarint(bytes, offset);
        const count = countResult.value;
        offset = countResult.offset;
        const indices = [];
        for (let k = 0; k < count; k += 1) {
          const idxResult = readVarint(bytes, offset);
          indices.push(idxResult.value);
          offset = idxResult.offset;
        }
        answers.push(indices);
      }

      const cells = Array(headers.length).fill("");
      if (chooserIndex < names.length) {
        cells[nameIndex] = names[chooserIndex];
      }
      let answerIndex = 0;
      for (let i = 0; i < headers.length; i += 1) {
        if (i === nameIndex) {
          continue;
        }
        const indices = answers[answerIndex] || [];
        const picks = indices.map((idx) => names[idx]).filter(Boolean);
        cells[i] = picks.join(", ");
        answerIndex += 1;
      }
      lines.push(cells.map(escapeCsvCell).join(","));
    }

    return lines.join("\n");
  }

  function writeVarint(value, bytes) {
    let current = Math.max(0, Math.floor(value));
    while (current >= 128) {
      bytes.push((current % 128) + 128);
      current = Math.floor(current / 128);
    }
    bytes.push(current);
  }

  function readVarint(bytes, offset) {
    let value = 0;
    let shift = 0;
    let index = offset;
    while (index < bytes.length) {
      const byte = bytes[index];
      index += 1;
      value += (byte & 0x7f) * (2 ** shift);
      if ((byte & 0x80) === 0) {
        return { value, offset: index };
      }
      shift += 7;
    }
    throw new Error("Link dati non valido.");
  }

  function writeString(text, bytes) {
    const encoded = new TextEncoder().encode(text);
    writeVarint(encoded.length, bytes);
    encoded.forEach((byte) => bytes.push(byte));
  }

  function readString(bytes, offset) {
    const lengthResult = readVarint(bytes, offset);
    const length = lengthResult.value;
    const start = lengthResult.offset;
    const end = start + length;
    if (end > bytes.length) {
      throw new Error("Link dati non valido.");
    }
    const chunk = bytes.slice(start, end);
    return { value: new TextDecoder().decode(chunk), offset: end };
  }

  function readListOfStrings(bytes, offset) {
    const countResult = readVarint(bytes, offset);
    const count = countResult.value;
    let currentOffset = countResult.offset;
    const values = [];
    for (let i = 0; i < count; i += 1) {
      const item = readString(bytes, currentOffset);
      values.push(item.value);
      currentOffset = item.offset;
    }
    return { value: values, offset: currentOffset };
  }

  async function encodeLinkPayload(payload) {
    if (payload instanceof Uint8Array) {
      if (typeof CompressionStream === "function") {
        const compressed = await gzipCompressBytes(payload);
        return `gzb.${base64UrlEncodeBytes(compressed)}`;
      }
      return `bin.${base64UrlEncodeBytes(payload)}`;
    }
    if (typeof CompressionStream === "function") {
      const compressed = await gzipCompress(payload);
      return `gz.${base64UrlEncodeBytes(compressed)}`;
    }
    return `raw.${base64UrlEncode(payload)}`;
  }

  async function decodeLinkPayload(encoded) {
    if (encoded.startsWith("gzb.")) {
      const bytes = base64UrlDecodeBytes(encoded.slice(4));
      if (!bytes) {
        setStatus("Link dati non valido.", true);
        return null;
      }
      const decompressed = await gzipDecompressBytes(bytes);
      if (!decompressed) {
        return null;
      }
      return { kind: "bytes", value: decompressed };
    }
    if (encoded.startsWith("bin.")) {
      const bytes = base64UrlDecodeBytes(encoded.slice(4));
      if (!bytes) {
        setStatus("Link dati non valido.", true);
        return null;
      }
      return { kind: "bytes", value: bytes };
    }
    if (encoded.startsWith("gz.")) {
      const bytes = base64UrlDecodeBytes(encoded.slice(3));
      if (!bytes) {
        setStatus("Link dati non valido.", true);
        return null;
      }
      const text = await gzipDecompress(bytes);
      return text ? { kind: "text", value: text } : null;
    }
    if (encoded.startsWith("raw.")) {
      return { kind: "text", value: base64UrlDecode(encoded.slice(4)) };
    }
    const bytes = base64UrlDecodeBytes(encoded);
    if (bytes) {
      const text = await gzipDecompress(bytes, true);
      if (text) {
        return { kind: "text", value: text };
      }
    }
    const fallback = base64UrlDecode(encoded);
    return fallback ? { kind: "text", value: fallback } : null;
  }

  async function gzipCompressBytes(bytes) {
    const stream = new CompressionStream("gzip");
    const writer = stream.writable.getWriter();
    writer.write(bytes);
    writer.close();
    const buffer = await new Response(stream.readable).arrayBuffer();
    return new Uint8Array(buffer);
  }

  async function gzipDecompressBytes(bytes, silentFailure) {
    if (typeof DecompressionStream !== "function") {
      if (!silentFailure) {
        setStatus("Il browser non supporta la decompressione dei link.", true);
      }
      return null;
    }
    try {
      const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream("gzip"));
      const buffer = await new Response(stream).arrayBuffer();
      return new Uint8Array(buffer);
    } catch (error) {
      if (!silentFailure) {
        setStatus("Link dati non valido.", true);
      }
      return null;
    }
  }

  async function gzipCompress(text) {
    const encoder = new TextEncoder();
    return gzipCompressBytes(encoder.encode(text));
  }

  async function gzipDecompress(bytes, silentFailure) {
    const decompressed = await gzipDecompressBytes(bytes, silentFailure);
    if (!decompressed) {
      return null;
    }
    return new TextDecoder().decode(decompressed);
  }

  async function initializeFromStorage() {
    const restored = await restoreFromLink();
    if (restored) {
      return;
    }
    if (restoreDatasets()) {
      return;
    }
  }

  function minMaxArray(values) {
    if (!values.length) {
      return { min: 0, max: 0 };
    }
    let min = Number.POSITIVE_INFINITY;
    let max = Number.NEGATIVE_INFINITY;
    values.forEach((value) => {
      min = Math.min(min, value);
      max = Math.max(max, value);
    });
    if (!Number.isFinite(min) || !Number.isFinite(max)) {
      return { min: 0, max: 0 };
    }
    return { min, max };
  }

  function flattenMatrix(matrix) {
    return matrix.reduce((acc, row) => acc.concat(row), []);
  }

  function getMinMaxConfig(matrix, rowTotals, colTotals, colorConfig) {
    const matrixValues = flattenMatrix(matrix);
    const totalsValues = []
      .concat(rowTotals || [])
      .concat(colTotals || []);
    const combinedValues = matrixValues.concat(totalsValues);

    const matrixRange = minMaxArray(matrixValues);
    const totalsRange = minMaxArray(totalsValues);
    const combinedRange = minMaxArray(combinedValues);

    const pickRange = (scope) => {
      if (scope === "combined") {
        return combinedRange;
      }
      if (scope === "totals") {
        return totalsRange;
      }
      return matrixRange;
    };

    return {
      matrix: pickRange(colorConfig?.matrix?.scope || "matrix"),
      totals: pickRange(colorConfig?.totals?.scope || "totals")
    };
  }

  function applyHeatmap(cell, value, min, max, palette) {
    if (!palette) {
      return;
    }
    const t = min === max ? 0 : (value - min) / (max - min);
    const color = palette.length === 2 ? interpolateBi(palette, t) : interpolateTri(palette, t);
    cell.style.backgroundColor = color;
    cell.style.color = textColorFor(color);
  }

  function applySummaryColors(table, analysis) {
    const dataRows = Array.from(table.querySelectorAll("tbody tr"));
    const values = analysis.summaryRows;
    if (!dataRows.length) {
      return;
    }

    const columns = [
      { index: 1, palette: PALETTE.posMatrix },
      { index: 2, palette: PALETTE.posMatrix },
      { index: 3, palette: PALETTE.posMatrix },
      { index: 4, palette: PALETTE.posMatrix },
      { index: 5, palette: PALETTE.negMatrix },
      { index: 6, palette: PALETTE.negMatrix },
      { index: 7, palette: PALETTE.negMatrix },
      { index: 8, palette: PALETTE.negMatrix },
      { index: 9, palette: PALETTE.posMatrix },
      { index: 10, palette: PALETTE.negMatrix },
      { index: 11, palette: PALETTE.posMatrix },
      { index: 12, palette: PALETTE.negMatrix },
      { index: 13, palette: PALETTE.posMatrix },
      { index: 14, palette: PALETTE.negMatrix },
      { index: 15, palette: PALETTE.nonRic },
      { index: 16, palette: PALETTE.nonRic }
    ];

    const columnValues = new Map();
    columns.forEach(({ index }) => {
      columnValues.set(index, values.map((row) => getSummaryValue(row, index)));
    });

    const columnRanges = new Map();
    columnValues.forEach((vals, index) => {
      columnRanges.set(index, minMaxArray(vals));
    });

    dataRows.forEach((row, rowIndex) => {
      const cells = row.querySelectorAll("th, td");
      columns.forEach(({ index, palette }) => {
        const cell = cells[index];
        if (!cell) {
          return;
        }
        const value = getSummaryValue(values[rowIndex], index);
        const range = columnRanges.get(index);
        applyHeatmap(cell, value, range.min, range.max, palette);
      });
    });
  }

  function getSummaryValue(row, index) {
    switch (index) {
      case 1:
        return row.positiveReceived.Tecniche;
      case 2:
        return row.positiveReceived.Attitudinali;
      case 3:
        return row.positiveReceived.Sociali;
      case 4:
        return row.positiveReceived.Totali;
      case 5:
        return row.negativeReceived.Tecniche;
      case 6:
        return row.negativeReceived.Attitudinali;
      case 7:
        return row.negativeReceived.Sociali;
      case 8:
        return row.negativeReceived.Totali;
      case 9:
        return row.positiveGiven;
      case 10:
        return row.negativeGiven;
      case 11:
        return row.reciprociPos;
      case 12:
        return row.reciprociNeg;
      case 13:
        return row.forzaLegami;
      case 14:
        return row.forzaAntagonismo;
      case 15:
        return row.nonRicambiateDate;
      case 16:
        return row.nonRicambiateRicevute;
      default:
        return 0;
    }
  }

  function applyLabelFill(cell, value, mode) {
    const normalized = value.toLowerCase();
    if (mode === "positive") {
      if (normalized === "alta") {
        setCellFill(cell, "#ccffcc");
      } else if (normalized === "media") {
        setCellFill(cell, "#ffffcc");
      } else if (normalized === "bassa") {
        setCellFill(cell, "#ffcccc");
      }
      return;
    }

    if (normalized === "alta") {
      setCellFill(cell, "#ffcccc");
    } else if (normalized === "media") {
      setCellFill(cell, "#ffffcc");
    } else if (normalized === "bassa") {
      setCellFill(cell, "#ccffcc");
    }
  }

  function applyEquilibrioFill(cell, value) {
    const normalized = value.toLowerCase();
    if (normalized === "selettiva") {
      setCellFill(cell, "#ffffcc");
    } else if (normalized === "bilanciata") {
      setCellFill(cell, "#ccffcc");
    } else if (normalized === "ignorata") {
      setCellFill(cell, "#ffcccc");
    }
  }

  function applyEtichettaFill(cell, value) {
    const normalized = value.toLowerCase();
    const positiveHints = ["leader positiva", "leader silenziosa", "leader", "stimata", "benvoluta", "apprezzata", "figura di riferimento"];
    const neutralHints = ["neutrale", "bilanciata", "presenza discreta"];
    const negativeHints = ["controversa", "esclusa", "invisibile", "marginale", "trascurata", "non considerata", "dispersa"];

    if (positiveHints.some((hint) => normalized.includes(hint))) {
      setCellFill(cell, "#ccffcc");
      return;
    }
    if (negativeHints.some((hint) => normalized.includes(hint))) {
      setCellFill(cell, "#ffcccc");
      return;
    }
    if (neutralHints.some((hint) => normalized.includes(hint))) {
      setCellFill(cell, "#ffffcc");
    }
  }

  function setCellFill(cell, color) {
    cell.style.backgroundColor = color;
    cell.style.color = "#1c201a";
  }

  function interpolateBi(colors, t) {
    const [a, b] = colors;
    return mixHex(a, b, t);
  }

  function interpolateTri(colors, t) {
    const [a, b, c] = colors;
    if (t <= 0.5) {
      return mixHex(a, b, t / 0.5);
    }
    return mixHex(b, c, (t - 0.5) / 0.5);
  }

  function mixHex(a, b, t) {
    const ca = hexToRgb(a);
    const cb = hexToRgb(b);
    const r = Math.round(ca.r + (cb.r - ca.r) * t);
    const g = Math.round(ca.g + (cb.g - ca.g) * t);
    const bVal = Math.round(ca.b + (cb.b - ca.b) * t);
    return `rgb(${r}, ${g}, ${bVal})`;
  }

  function hexToRgb(hex) {
    const clean = hex.replace("#", "");
    const num = parseInt(clean, 16);
    return {
      r: (num >> 16) & 255,
      g: (num >> 8) & 255,
      b: num & 255
    };
  }

  function textColorFor(rgb) {
    const match = rgb.match(/rgb\\((\\d+),\\s*(\\d+),\\s*(\\d+)\\)/);
    if (!match) {
      return "#1c201a";
    }
    const r = Number(match[1]);
    const g = Number(match[2]);
    const b = Number(match[3]);
    const luminance = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
    return luminance > 0.65 ? "#1c201a" : "#fdfcf8";
  }

  function extractCode(value) {
    const trimmed = value.trim();
    const match = trimmed.match(/#(?:[^=]*=)?(.+)$/);
    if (match) {
      return match[1];
    }
    if (trimmed.includes(`${LINK_PARAM}=`)) {
      const parts = trimmed.split(`${LINK_PARAM}=`);
      return parts[parts.length - 1].trim();
    }
    return trimmed;
  }
})();
