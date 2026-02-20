const { log } = Logger;

const CONFIG = {
  IDS: {
    MATS_JSON: "1FJq3_zyAsPXWyfqFwQcCxF6QJuMhqDYl",
    SOURCE_SS: "1BawYT9zfDW0yvIAsxQ40kfWmjhQWbEP0Z3l04ISF5nQ",
    TARGET_FOLDER: "1ufo4br3xBVDkY42Gq9UvYS0tX3olp8ip",
  },
  URLS: {
    MATS_JSON:
      "https://drive.google.com/file/d/1FJq3_zyAsPXWyfqFwQcCxF6QJuMhqDYl/view?usp=drive_link",
    TERMS_JSON:
      "https://drive.google.com/file/d/1TC8ym2p4XI36qH5PLTdVI4RpIeZHEEQu/view?usp=drive_link",
    BOOKS_SP:
      "https://docs.google.com/spreadsheets/d/1VttI_ClE-_Fd-LBjBvSyTWL0KS8Qo7XkCeSWAueLqB8/edit?gid=257350607#gid=257350607",
    BOOKS_JSON:
      "https://drive.google.com/file/d/1gDV_eK4lognr-YZTQvcUvH9f4F505yM1/view?usp=drive_link",
    JOURNAL_SP:
      "https://docs.google.com/spreadsheets/d/1lBmOcHskiPVYu3nFKpIm3hqGIL4W57u1IVw_PoR3zjA/edit?gid=1797529589#gid=1797529589",
    JOURNAL_JSON:
      "https://drive.google.com/file/d/1TnPdgAx5tOVJZFvWFTv1M4nmeuRagRBH/view?usp=drive_link",

  },
};

/**
 * UTILS
 */
const getId = (input) => {
  if (!input.includes("/")) return input;

  const match = input.match(/\/d\/([a-zA-Z0-9_-]+)/);

  if (match && match[1]) {
    return match[1];
  }

  const terms = input.split("/");
  return terms[terms.length - 2] || input;
};

const getDataFromJson = (id) =>
  JSON.parse(DriveApp.getFileById(getId(id)).getBlob().getDataAsString());

const include = (filename) =>
  HtmlService.createHtmlOutputFromFile(filename).getContent();

function getSheetData(id, name, stringed = false) {
  const sheet = SpreadsheetApp.openById(id).getSheetByName(name);
  const range = sheet.getDataRange();
  return stringed ? range.getDisplayValues() : range.getValues();
}

function exportSheetToJSON(source, target, fieldMapping = []) {
  const [headers, ...rows] = getSheetData(source.id, source.sheetName);
  const [srcFields, destFields] = fieldMapping;

  const data = rows.map((row) => {
    const obj = {};
    headers.forEach((h, i) => {
      if (!srcFields) {
        obj[h] = row[i];
      } else {
        const fieldIdx = srcFields.indexOf(h);
        if (fieldIdx !== -1) {
          const key = destFields ? destFields[fieldIdx] : h;
          obj[key] = row[i];
        }
      }
    });
    return obj;
  });

  const jsonString = JSON.stringify(data, null, 2);
  const folder = DriveApp.getFolderById(target.folderId);
  const fileName = `${target.fileName}.json`;
  const files = folder.getFilesByName(fileName);

  files.hasNext()
    ? files.next().setContent(jsonString)
    : folder.createFile(fileName, jsonString, MimeType.PLAIN_TEXT);
}

/**
 * CORE FUNCTIONS
 */

function getAllData() {
  const { IDS, URLS } = CONFIG
  return {
    journal: getDataFromJson(URLS.JOURNAL_JSON),
    materiel: getDataFromJson(IDS.MATS_JSON),
    terminaux: getDataFromJson(URLS.TERMS_JSON),
    resas: getDataFromJson(URLS.BOOKS_JSON)
  };
}

function doGet() {
  const fullData = getAllData();
  const template = HtmlService.createTemplateFromFile("index");
  template.initialData = JSON.stringify(fullData);

  return template
    .evaluate()
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .setTitle("Inventaire SDR avec VueJS");
}
function doPost(e) {

}

/**
 * TASKS
 */

function getTerminals() {
  const terminals = DriveApp.getFileById(getId(CONFIG.URLS.TERMS_JSON))
    .getBlob()
    .getDataAsString();
  log(JSON.parse(terminals)[0]);
}

function saveTerminals() {
  const mapping = [
    [
      "Etiquette",
      "Modèle",
      "Nom d'hôte",
      "Environnement",
      "Emplacement 2",
      "En service",
      "Date installation",
      "Catégorie",
      "Mobilité",
      "OS",
      "Assignation",
      "Date la plus récente",
      "NB jours écoulés",
      "Sup 1 an",
    ],
    [
      "Etiquette",
      "Modèle",
      "Nom d'hôte",
      "Environnement",
      "Emplacement",
      "En service",
      "Installé le",
      "Catégorie",
      "Mobilité",
      "OS",
      "Assignation",
      "Dernière utilisation",
      "Jours écoulés",
      "Obsolète",
    ],
  ];

  exportSheetToJSON(
    { id: getId(CONFIG.URLS.BOOKS_SP), sheetName: "Terminaux" },
    { folderId: CONFIG.IDS.TARGET_FOLDER, fileName: "terminaux" },
    mapping,
  );
}

function saveMats() {
  const mapping = [
    [
      "ID matériel",
      "Etiquette",
      "N° Série",
      "Modèle",
      "Nom d'hôte",
      "Lot",
      "Environnement",
      "Elément",
      "N° de salle",
      "Emplacement",
      "Position",
      "Oasis",
      "Remarque",
      "En service",
      "Catégorie",
      "Mobilité",
      "Type d'affectation",
      "CCU",
      "Infrastructure",
    ],
    [
      "ID",
      "Etiquette",
      "N° de série",
      "Modèle",
      "Nom d'hôte",
      "Lot",
      "Environnement",
      "Elément",
      "Salle",
      "Emplacement",
      "Position",
      "Oasis",
      "Remarque",
      "En service",
      "Catégorie",
      "Mobilité",
      "Propriétaire",
      "CCU",
      "Infrastructure",
    ],
  ];

  exportSheetToJSON(
    { id: CONFIG.IDS.SOURCE_SS, sheetName: "Matériel SDR" },
    { folderId: CONFIG.IDS.TARGET_FOLDER, fileName: "matériel" },
    mapping,
  );
}

function getModels() {
  const [, ...values] = getSheetData(CONFIG.IDS.SOURCE_SS, "Modèles utilisés");
  values.forEach((row) => log(row[3]?.length || 0));
}

function getMats() {
  return DriveApp.getFileById(CONFIG.IDS.MATS_JSON).getBlob().getDataAsString();
}

function saveBooks() {
  const csvFileId = getId("1D7P6JTvttrs45p1QwyHRyC1vOOBDE1Nn");
  const booksFileId = getId(
    "https://drive.google.com/file/d/1gDV_eK4lognr-YZTQvcUvH9f4F505yM1/view?usp=drive_link",
  );
  const oldbooksFileId = getId(
    "https://drive.google.com/file/d/1xyPz0X1d0R6gmPC_vag1wmUFPhLTpJuT/view?usp=drive_link",
  );
  log(csvFileId);
  log(booksFileId);
  log(oldbooksFileId);
  const srcData = Utilities.parseCsv(
    DriveApp.getFileById(csvFileId).getBlob().getDataAsString(),
  );
  const [headers, ...values] = srcData;
  const mapper = [
    [
      "Clé de ticket",
      // "ID de ticket",
      "Résumé",
      "Personne assignée",
      // "ID de la personne assignée",
      // "Rapporteur",
      // "ID de rapporteur",
      // "Composants",
      // "Composants",
      "État",
      "Création",
      "Champs personnalisés (Date de début)",
      "Champs personnalisés (Date de fin)",
      "Résolu",
      "Résolution",
    ],
    [
      "Ticket",
      // "ID de ticket",
      "Résumé",
      "Demandeur",
      // "ID de la personne assignée",
      // "Rapporteur",
      // "ID de rapporteur",
      // "Composants",
      // "Composants",
      "Etat",
      "Date de création",
      "Date de début",
      "Date de fin",
      "Date de résolution",
      "Résolution",
    ],
  ];
  const books = [];
  const oldbooks = [];
  values.map((row) => {
    const fields = new Set(mapper[0]);
    const foundBook = {};

    mapper[0].forEach((item, k) => {
      const index = headers.findIndex((h) => h == item);
      // if (item=="Résumé")log(index)
      foundBook[mapper[1][k]] = row[index];
    });
    foundBook["Date de création"] = toUniversalDate(
      foundBook["Date de création"],
    );
    foundBook["Date de début"] = toUniversalDate(foundBook["Date de début"]);
    foundBook["Date de résolution"] = toUniversalDate(
      foundBook["Date de résolution"],
    );
    foundBook["Date de fin"] = toUniversalDate(foundBook["Date de fin"]);
    const end = foundBook["Date de fin"];
    if (typeof end == "string" && end != "") {
      const year = end.slice(0, 4) * 1;
      const valid = year >= new Date().getFullYear();
      valid ? books.push(foundBook) : oldbooks.push(foundBook);
    }
  });

  DriveApp.getFileById(booksFileId).setContent(JSON.stringify(books));
  DriveApp.getFileById(oldbooksFileId).setContent(JSON.stringify(oldbooks));
}
function toUniversalDate(dateStr) {
  if (!dateStr) return "";

  const [day, monthAbbr, yearShort] = dateStr.split(" ")[0].split("/");

  const monthMap = {
    janv: "01",
    févr: "02",
    mars: "03",
    avr: "04",
    mai: "05",
    juin: "06",
    juil: "07",
    août: "08",
    sept: "09",
    oct: "10",
    nov: "11",
    déc: "12",
  };

  const cleanMonth = monthAbbr.replace(".", "").toLowerCase();
  const month = monthMap[cleanMonth] || "01";

  return `20${yearShort}-${month}-${day.padStart(2, "0")}`;
}
function saveJournal() {
  const { IDS,URLS } = CONFIG;

  exportSheetToJSON(
    { id: getId(URLS.JOURNAL_SP), sheetName: "Activité SDR" },
    { folderId: IDS.TARGET_FOLDER, fileName: "journal" },[]
  )
}