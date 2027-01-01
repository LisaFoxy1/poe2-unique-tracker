import { readFile, stat } from "@tauri-apps/plugin-fs";
import { read, utils, type WorkBook } from "xlsx";

const MAX_WORKBOOK_BYTES = 64 * 1024 * 1024;
const MAX_SHEETS = 128;
const MAX_ROWS = 200_000;
const MAX_COLUMNS = 128;
const MAX_TOTAL_CELLS = 5_000_000;

export function validateWorkbookSize(size: number) {
  if (!Number.isSafeInteger(size) || size <= 0) {
    throw new Error("The Excel workbook is empty or invalid.");
  }

  if (size > MAX_WORKBOOK_BYTES) {
    throw new Error(
      "The Excel workbook exceeds the 64 MB size limit.",
    );
  }
}

export function validateWorkbookBounds(workbook: WorkBook) {
  if (
    workbook.SheetNames.length === 0 ||
    workbook.SheetNames.length > MAX_SHEETS
  ) {
    throw new Error(
      "The Excel workbook contains an invalid number of worksheets.",
    );
  }

  let totalCells = 0;

  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];

    if (!sheet || !sheet["!ref"]) {
      continue;
    }

    const range = utils.decode_range(sheet["!ref"]);

    const coordinates = [
      range.s.r,
      range.s.c,
      range.e.r,
      range.e.c,
    ];

    if (
      coordinates.some(
        (value) => !Number.isSafeInteger(value) || value < 0,
      )
    ) {
      throw new Error("The workbook contains an invalid worksheet range.");
    }

    const rows = range.e.r - range.s.r + 1;
    const columns = range.e.c - range.s.c + 1;

    if (
      rows <= 0 ||
      columns <= 0 ||
      rows > MAX_ROWS ||
      columns > MAX_COLUMNS
    ) {
      throw new Error(
        `Worksheet "${sheetName}" exceeds the supported dimensions.`,
      );
    }

    totalCells += rows * columns;

    if (totalCells > MAX_TOTAL_CELLS) {
      throw new Error(
        "The workbook contains too many cells.",
      );
    }
  }
}

export async function readValidatedWorkbook(
  path: string,
  options: {
    cellStyles?: boolean;
    xlsxOnly?: boolean;
  } = {},
) {
  const extension = path.toLowerCase().split(".").pop();

  if (
    extension !== "xlsx" &&
    (extension !== "xls" || options.xlsxOnly)
  ) {
    throw new Error("Unsupported Excel file format.");
  }

  const fileInfo = await stat(path);

  if (!fileInfo.isFile) {
    throw new Error("The selected path is not a file.");
  }

  validateWorkbookSize(fileInfo.size);

  const fileBytes = await readFile(path);

  validateWorkbookSize(fileBytes.byteLength);

  const xlsxHeader = [0x50, 0x4b, 0x03, 0x04];

  const xlsHeader = [
    0xd0, 0xcf, 0x11, 0xe0,
    0xa1, 0xb1, 0x1a, 0xe1,
  ];

  const expectedHeader =
    extension === "xlsx" ? xlsxHeader : xlsHeader;

  if (
    !expectedHeader.every(
      (byte, index) => fileBytes[index] === byte,
    )
  ) {
    throw new Error(
      "The selected file is not a supported Excel workbook.",
    );
  }

  const workbook = read(fileBytes, {
    type: "array",
    cellFormula: false,
    cellHTML: false,
    cellStyles: options.cellStyles ?? false,
  });

  validateWorkbookBounds(workbook);

  return { workbook, fileBytes };
}