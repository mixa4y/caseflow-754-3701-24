import fs from "node:fs/promises";
import path from "node:path";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const [inputArg, outputArg] = process.argv.slice(2);
if (!inputArg || !outputArg) {
  throw new Error("Usage: update_workflow_register.mjs <input.xlsx> <output.xlsx>");
}

const inputPath = path.resolve(inputArg);
const outputPath = path.resolve(outputArg);
if (inputPath.toLowerCase() === outputPath.toLowerCase()) {
  throw new Error("The output workbook must be a new file; overwriting the input workbook is forbidden");
}

const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(inputPath));

const control = workbook.worksheets.getItem("Контроль");
control.getRange("B6").values = [[
  "У кожному провадженні рекурсивно: спочатку документи від суду, потім мої документи; охоплювати всі підпапки.",
]];
control.getRange("A25").values = [[
  "1. Додавайте матеріали до 00_INBOX\\<провадження>\\01_ВІД_СУДУ або 02_МОЇ_ДОКУМЕНТИ; усі підпапки опрацьовуються рекурсивно.",
]];
control.getRange("A27").values = [[
  "3. Повідомте, що папки готові: головний агент обходить усі підпапки, а агент короткого змісту працює паралельно.",
]];
control.getRange("A33:H33").copyFrom(control.getRange("A32:H32"), "all");
control.getRange("A33:H33").clear({ applyTo: "contents" });
control.getRange("A33").values = [[
  "9. Для мого документа первинним є провадження, зазначене у самому документі; інше розміщення судом фіксується як перехресний зв’язок.",
]];

const proceedings = workbook.worksheets.getItem("Провадження");
const used = proceedings.getUsedRange(true);
if (!used) throw new Error("The Провадження sheet is empty");
const values = used.values;
const headers = values[0].map((value) => String(value ?? "").trim());
const proceedingColumn = headers.indexOf("Номер провадження");
const noteColumn = headers.indexOf("Примітки");
if (proceedingColumn < 0 || noteColumn < 0) {
  throw new Error("Required columns were not found on the Провадження sheet");
}

const relationshipNotes = new Map([
  [
    "6/754/166/26",
    "Створене судом провадження; сюди фактично долучено заяву користувача, подану у 6/754/253/25. Первинне провадження за документом — 6/754/253/25.",
  ],
  [
    "6/754/253/25",
    "Первинне провадження за заявою користувача; суд фактично долучив заяву до створеного 6/754/166/26. Зберігати перехресний зв’язок.",
  ],
]);

const updatedProceedings = [];
for (let index = 1; index < values.length; index += 1) {
  const proceeding = String(values[index][proceedingColumn] ?? "").trim();
  const relationship = relationshipNotes.get(proceeding);
  if (!relationship) continue;
  const existing = String(values[index][noteColumn] ?? "").trim();
  const combined = existing.includes(relationship) ? existing : [existing, relationship].filter(Boolean).join(" ");
  proceedings.getCell(index, noteColumn).values = [[combined]];
  updatedProceedings.push(proceeding);
}
if (updatedProceedings.length !== relationshipNotes.size) {
  throw new Error(`Not all cross-proceeding rows were found: ${updatedProceedings.join(", ")}`);
}

await fs.mkdir(path.dirname(outputPath), { recursive: true });
const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(outputPath);

console.log(
  JSON.stringify({
    output: outputPath,
    control_cells: ["B6", "A25", "A27", "A33"],
    updated_proceedings: updatedProceedings,
  }),
);
