export {};

declare global {
  interface PDFParams {
    [key: string]: string | number | boolean;
    exportFormat: "pdf";
    format: "pdf";
    gid: number;
    size: string;
    portrait: boolean;
    fitw: boolean;
    scale: number;
    top_margin: number;
    right_margin: number;
    bottom_margin: number;
    left_margin: number;
    horizontal_alignment: "LEFT" | "CENTER" | "RIGHT";
    vertical_alignment: "TOP" | "CENTER" | "BOTTOM";
    printtitle: boolean;
    sheetnames: boolean;
    gridlines: boolean;
    fzr: boolean;
    fzc: boolean;
  }
}
