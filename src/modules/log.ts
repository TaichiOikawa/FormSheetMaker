import { Spreadsheet } from "./db";

export class Logger {
  private readonly ss: Spreadsheet = new Spreadsheet().from(
    SpreadsheetApp.getActiveSpreadsheet().getId(),
  );
  private readonly logSheet = this.ss.createOrFindSheet("☆ログ");

  private write(level: "LOG" | "WARN" | "ERROR", args: unknown[]) {
    this.logSheet.insert({
      日時: new Date(),
      ログレベル: level,
      内容: JSON.stringify(args),
    });
  }

  log(...args: unknown[]) {
    console.log(...args);
    this.write("LOG", args);
  }

  error(...args: unknown[]) {
    console.error(...args);
    this.write("ERROR", args);
  }

  warn(...args: unknown[]) {
    console.warn(...args);
    this.write("WARN", args);
  }
}
