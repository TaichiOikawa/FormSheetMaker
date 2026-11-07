import { Spreadsheet } from "./modules/db";
import { Logger } from "./modules/log";

const settingsRange = {
  customBoolean: "C3",
  customSheetName: "D4",
  autoSheetNameCells: ["D3", "E3", "F3"],
  autoSheetNameDelimiter: "D2",
  sendEmail: "C6",
  sendEmailWithPdf: "C8",
  pdf: {
    size: "D12",
    portrait: "D13",
    fitw: "D14",
    scale: "D15",
    top_margin: "D16",
    right_margin: "D17",
    bottom_margin: "D18",
    left_margin: "D19",
    horizontal_alignment: "D20",
    vertical_alignment: "D21",
    printtitle: "D22",
    sheetnames: "D23",
    gridlines: "D24",
    fzr: "D25",
    fzc: "D26",
  },
  email: {
    title: "C30",
    body: "C31",
    cc: "C32",
    bcc: "C33",
  },
};

const logger = new Logger();

export function main() {}

function getRequiredSheet(
  spreadsheet: GoogleAppsScript.Spreadsheet.Spreadsheet,
  sheetName: string,
): GoogleAppsScript.Spreadsheet.Sheet {
  const sheet = spreadsheet.getSheetByName(sheetName);
  if (!sheet) {
    logger.error("必須シートが見つかりません", { sheetName });
    throw new Error(`Sheet not found: ${sheetName}`);
  }
  return sheet;
}

function escapeRegExp(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function replacePlaceholders(
  template: string,
  values: Record<string, string>,
): string {
  let replaced = template;
  Object.entries(values).forEach(([key, value]) => {
    const escapedPlaceholder = escapeRegExp(`{{${key}}}`);
    replaced = replaced.replace(new RegExp(escapedPlaceholder, "g"), value);
  });
  return replaced;
}

export function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu("FormSheetMaker")
    .addItem("PDF URLを生成", "testCreateUrlForPdf")
    .addSubMenu(
      ui
        .createMenu("質問を取得")
        .addItem("質問をクリアして取得（上書き）", "writeFormQuestions")
        .addItem("質問を取得（更新）", "updateFormQuestions"),
    )
    .addToUi();
}

interface FormQuestion {
  title: string;
}

function getFormQuestionsFromForm(): FormQuestion[] {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const formUrl = spreadsheet.getFormUrl();
  if (!formUrl) {
    logger.error(
      "getFormQuestionsFromForm: フォームURLがスプレッドシートに紐付いていません",
    );
    throw new Error("No form linked to this spreadsheet.");
  }
  const form = FormApp.openByUrl(formUrl);

  if (!form) {
    logger.error("getFormQuestionsFromForm: フォームを開けませんでした", {
      formUrl,
    });
    throw new Error(`Form with URL ${formUrl} not found.`);
  }

  const items = form.getItems();
  const questions: FormQuestion[] = items.map((item) => ({
    title: item.getTitle(),
  }));

  return questions;
}

export function getFormQuestions(): FormQuestion[] {
  const questions = getFormQuestionsFromForm();
  return questions;
}

export function writeFormQuestions() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const questions = getFormQuestionsFromForm();
  const questionsSheet = getRequiredSheet(spreadsheet, "★質問キー設定");

  questionsSheet.clearContents();
  questionsSheet.appendRow(["質問タイトル", "埋め込みキー"]);
  questionsSheet.appendRow(["タイムスタンプ", "timestamp"]);
  questionsSheet.appendRow(["メールアドレス", "email"]);

  questions.forEach((q) => {
    questionsSheet.appendRow([q.title, "未入力"]);
  });
  logger.log("質問キー設定シートを上書きしました", {
    count: questions.length,
  });
}

export function updateFormQuestions() {
  const currentTitles = Array.from(
    new Set(getFormQuestionsFromForm().map((question) => question.title)),
  );
  const currentTitleSet = new Set(currentTitles);
  const reservedTitles = new Set(["タイムスタンプ", "メールアドレス"]);

  const ss = new Spreadsheet().from(
    SpreadsheetApp.getActiveSpreadsheet().getId(),
  );
  const questionsSheet = ss.at("★質問キー設定");
  const existingTitles = Array.from(
    new Set(
      questionsSheet
        .findAll()
        .map((row) => row.質問タイトル)
        .filter(
          (title): title is string =>
            typeof title === "string" &&
            title !== "" &&
            !reservedTitles.has(title),
        ),
    ),
  );

  const newQuestions = currentTitles.filter(
    (title) => !existingTitles.includes(title),
  );
  newQuestions.forEach((title) => {
    questionsSheet.insert({ 質問タイトル: title, 埋め込みキー: "未入力" });
  });

  const removedQuestions = existingTitles.filter(
    (title) => !currentTitleSet.has(title),
  );
  removedQuestions.forEach((title) => {
    questionsSheet.delete({ 質問タイトル: title });
  });

  logger.log("質問キー設定シートを更新しました", {
    added: newQuestions.length,
    removed: removedQuestions.length,
  });
}

export function ON_FORM_SUBMIT(e: GoogleAppsScript.Events.SheetsOnFormSubmit) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const settingsSheet = getRequiredSheet(spreadsheet, "★設定");

  // Replace Keys
  logger.log("フォーム送信を検知しました", { namedValues: e.namedValues });
  const renamedValues = replaceKeys(e.namedValues);

  // Create Sheet
  const templateSheet = getRequiredSheet(spreadsheet, "☆テンプレート");
  const newSheet = templateSheet.copyTo(spreadsheet);

  let newSheetName = "New Sheet";
  if (settingsSheet.getRange(settingsRange.customBoolean).getValue()) {
    // カスタム設定
    const newSheetNameCustom = settingsSheet
      .getRange(settingsRange.customSheetName)
      .getValue() as string;
    newSheetName = newSheetNameCustom.replace(
      /{{(.*?)}}/g,
      (_, key) => renamedValues[key] || "",
    );
  } else {
    // 質問タイトルから自動生成
    let newSheetNameQuestion = [
      ...settingsRange.autoSheetNameCells.map(
        (cell) => settingsSheet.getRange(cell).getValue() as string,
      ),
    ];
    newSheetNameQuestion = newSheetNameQuestion.filter(
      (name) => name && name.trim() !== "",
    );
    newSheetNameQuestion = newSheetNameQuestion.map((question) => {
      return renamedValues[question];
    });
    newSheetName = newSheetNameQuestion.join(
      settingsSheet.getRange(settingsRange.autoSheetNameDelimiter).getValue(),
    );
  }

  newSheet.setName(newSheetName);
  newSheet.setTabColor(null);
  newSheet.showSheet();

  // Write Values
  const templateRange = newSheet
    .getRange(1, 1, newSheet.getMaxRows(), newSheet.getMaxColumns())
    .getValues();
  for (let row = 0; row < templateRange.length; row++) {
    for (let col = 0; col < templateRange[row].length; col++) {
      let cellValue = templateRange[row][col];
      if (typeof cellValue === "string") {
        // Look for placeholders in the format {{key}}
        cellValue = replacePlaceholders(cellValue, renamedValues);
        templateRange[row][col] = cellValue;
      }
    }
  }
  newSheet
    .getRange(1, 1, templateRange.length, templateRange[0].length)
    .setValues(templateRange);

  if (settingsSheet.getRange(settingsRange.sendEmail).getValue()) {
    let blob: GoogleAppsScript.Base.Blob | undefined;
    if (settingsSheet.getRange(settingsRange.sendEmailWithPdf).getValue()) {
      const pdfOptions = getPdfOptions(templateSheet);
      const url = createUrlForPdf(spreadsheet, pdfOptions);
      const response = UrlFetchApp.fetch(url, {
        headers: {
          Authorization: `Bearer ${ScriptApp.getOAuthToken()}`,
        },
      });
      blob = response.getBlob().setName(`${newSheetName}.pdf`);
    }
    sendAnswerMail(renamedValues.email, renamedValues, blob);
  }
}

export function replaceKeys(namedValues: Record<string, string[]>) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const ss = new Spreadsheet().from(spreadsheet.getId());

  const questionKeySheet = ss.at("★質問キー設定");
  const renamedValues = Object.fromEntries(
    Object.entries(namedValues)
      .map(([key, value]) => {
        const mapping = questionKeySheet.find({ 質問タイトル: key })[0];
        const embeddedKey = mapping?.埋め込みキー;
        if (embeddedKey && embeddedKey !== "未入力") {
          return [embeddedKey as string, value[0]];
        }
        return undefined;
      })
      .filter((entry): entry is [string, string] => entry !== undefined),
  );
  return renamedValues;
}

export function testCreateUrlForPdf() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const templateSheet = getRequiredSheet(spreadsheet, "☆テンプレート");
  const pdfOptions = getPdfOptions(templateSheet);
  const url = createUrlForPdf(spreadsheet, pdfOptions);
  const script = `
		<style>
			body {
				font-family: Arial, sans-serif;
				padding: 20px;
				text-align: center;
			}
			.url-display {
				background-color: #f5f5f5;
				border: 1px solid #ddd;
				border-radius: 4px;
				padding: 10px;
				margin: 15px 0;
				word-break: break-all;
				font-family: monospace;
				font-size: 12px;
			}
			.button {
				background-color: #4285f4;
				color: white;
				border: none;
				padding: 12px 24px;
				font-size: 14px;
				border-radius: 4px;
				cursor: pointer;
				margin: 10px 5px;
				text-decoration: none;
				display: inline-block;
			}
			.button:hover {
				background-color: #3367d6;
			}
			.auto-open-note {
				color: #666;
				font-size: 12px;
				margin-top: 10px;
			}
		</style>
		<h3>PDF URL</h3>
		<div class="url-display">${url}</div>
		<div class="auto-open-note">ページは自動で開かれます。開かれない場合はポップアップを許可して、もう一度お試しください。</div>
		<script>window.open('${url}', '_blank').focus()</script>
	`;
  const html = HtmlService.createHtmlOutput(script);
  SpreadsheetApp.getUi().showModalDialog(html, "PDF URLを開く");
}

export function getPdfOptions(
  sheet: GoogleAppsScript.Spreadsheet.Sheet,
): PDFParams {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const settingsSheet = getRequiredSheet(spreadsheet, "★設定");
  return {
    exportFormat: "pdf",
    format: "pdf",
    gid: sheet.getSheetId(),
    size: settingsSheet.getRange(settingsRange.pdf.size).getValue() as string,
    portrait: settingsSheet
      .getRange(settingsRange.pdf.portrait)
      .getValue() as boolean,
    fitw: settingsSheet.getRange(settingsRange.pdf.fitw).getValue() as boolean,
    scale: parseFloat(
      settingsSheet.getRange(settingsRange.pdf.scale).getValue() as string,
    ),
    top_margin: parseFloat(
      settingsSheet.getRange(settingsRange.pdf.top_margin).getValue(),
    ),
    right_margin: parseFloat(
      settingsSheet.getRange(settingsRange.pdf.right_margin).getValue(),
    ),
    bottom_margin: parseFloat(
      settingsSheet.getRange(settingsRange.pdf.bottom_margin).getValue(),
    ),
    left_margin: parseFloat(
      settingsSheet.getRange(settingsRange.pdf.left_margin).getValue(),
    ),
    horizontal_alignment: settingsSheet
      .getRange(settingsRange.pdf.horizontal_alignment)
      .getValue() as "LEFT" | "CENTER" | "RIGHT",
    vertical_alignment: settingsSheet
      .getRange(settingsRange.pdf.vertical_alignment)
      .getValue() as "TOP" | "CENTER" | "BOTTOM",
    printtitle: settingsSheet
      .getRange(settingsRange.pdf.printtitle)
      .getValue() as boolean,
    sheetnames: settingsSheet
      .getRange(settingsRange.pdf.sheetnames)
      .getValue() as boolean,
    gridlines: settingsSheet
      .getRange(settingsRange.pdf.gridlines)
      .getValue() as boolean,
    fzr: settingsSheet.getRange(settingsRange.pdf.fzr).getValue() as boolean,
    fzc: settingsSheet.getRange(settingsRange.pdf.fzc).getValue() as boolean,
  };
}

export function createUrlForPdf(
  spreadsheet: GoogleAppsScript.Spreadsheet.Spreadsheet,
  params: PDFParams,
) {
  SpreadsheetApp.flush();
  const query = Object.keys(params)
    .map(
      (key) => `${encodeURIComponent(key)}=${encodeURIComponent(params[key])}`,
    )
    .join("&");
  return `https://docs.google.com/spreadsheets/d/${spreadsheet.getId()}/export?${query}`;
}

export function sendAnswerMail(
  toEmailAddress: string,
  replacedValues: Record<string, string>,
  blob?: GoogleAppsScript.Base.Blob,
) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const settingsSheet = getRequiredSheet(spreadsheet, "★設定");
  const subjectTemplate = settingsSheet
    .getRange(settingsRange.email.title)
    .getValue() as string;
  const bodyTemplate = settingsSheet
    .getRange(settingsRange.email.body)
    .getValue() as string;
  const subject = replacePlaceholders(subjectTemplate, replacedValues);
  const body = replacePlaceholders(bodyTemplate, replacedValues);
  const cc = settingsSheet
    .getRange(settingsRange.email.cc)
    .getValue() as string;
  const bcc = settingsSheet
    .getRange(settingsRange.email.bcc)
    .getValue() as string;

  GmailApp.sendEmail(toEmailAddress, subject, body, {
    cc: cc,
    bcc: bcc,
    attachments: blob ? [blob] : [],
  });
  logger.log("回答メールを送信しました", {
    to: toEmailAddress,
  });
}
