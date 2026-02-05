const fs = require("fs");
const XLSX = require("xlsx-js-style"); // ← 改这里
const _ = require("lodash");
const path = require("path");

async function run() {
  const config = JSON.parse(fs.readFileSync("config.json", "utf8"));
  const inputDir = config.input_dir;
  const outDir = config.out_dir;
  console.log({ inputDir, outDir });
  // 读取dir下的所有xlsx文件
  const files = fs.readdirSync(inputDir);
  const xlsxFiles = files
    .filter((file) => path.extname(file) === ".xlsx")
    .map((filePath) => path.join(__dirname, inputDir, filePath));
  // xlsxFiles.forEach((xlsxFilePath) => {
  //   handleOneXlsx(xlsxFilePath, config);
  // });
  console.log('处理中...')
  let i = 0;
  for (const xlsxFilePath of xlsxFiles) {
    await handleOneXlsx(xlsxFilePath, config)
    i++;
    console.log(`已处理${i}/${xlsxFiles.length}`)
  }
  return { status: 'done' };
}

async function handleOneXlsx(inputXlsxPath, config) {
  const wb = XLSX.readFile(inputXlsxPath);
  const ws = wb.Sheets[wb.SheetNames[0]];
  const data = XLSX.utils.sheet_to_json(ws);
  const agg = config.agg; // 分类聚合操作，不同的key
  const testData = data.slice();

  // 排序
  const [groupByKey, orderDesc] = config.group_by; // 按照哪个key分类
  // _.orderBy(testData, [groupByKey], [orderDesc]);

  // 分类聚合
  const groupedData = _.groupBy(testData, groupByKey);

  const orderedData = _.orderBy(Object.entries(groupedData),[0], [orderDesc]);
  debugger

  for (const [groupByKeyValue,arr] of orderedData) {
    const aggData = {
      [groupByKey]: groupByKeyValue + " 汇总",
    };
    for (const aggPropKey in agg) {
      const aggType = agg[aggPropKey];
      const aggFn = _[`${aggType}By`];
      if (!aggFn) {
        console.log(`不支持${aggType}聚合`);
        continue;
      }
      aggData[aggPropKey] = aggFn(arr, aggPropKey);
    }
    arr.push(aggData);
  }

  // 写入excel文件
  const outputFilePath = inputXlsxPath.replace(
    config.input_dir,
    config.out_dir
  );
  writeExcel(
    Object.values(groupedData).flat(),
    wb.SheetNames[0],
    outputFilePath.replace(".xlsx", "-handled.xlsx")
  );
 return { file: inputXlsxPath, status: 'done' };
}
function writeExcel(data, sheetName, filePath) {
  const ws = XLSX.utils.json_to_sheet(data);

  // 1. 自动列宽（可选）
  const colWidths = [];
  const range = XLSX.utils.decode_range(ws["!ref"]);
  for (let C = range.s.c; C <= range.e.c; ++C) {
    let max = 10;
    for (let R = range.s.r; R <= range.e.r; ++R) {
      const cell = ws[XLSX.utils.encode_cell({ r: R, c: C })];
      if (!cell || !cell.v) continue;
      const len = String(cell.v).length;
      if (len > max) max = len;
    }
    colWidths.push({ wch: Math.min(max + 2, 60) });
  }
  ws["!cols"] = colWidths;

  // 2. 样式示例：汇总行加粗 + 背景色
  for (let R = range.s.r; R <= range.e.r; ++R) {
    for (let C = range.s.c; C <= range.e.c; ++C) {
      const cell_address = XLSX.utils.encode_cell({ r: R, c: C });
      const cell = ws[cell_address];
      if (!cell) continue;

      // 判断是否为汇总行（你代码中是 groupByKeyValue + " 汇总"）
      if (cell.v && typeof cell.v === "string" && cell.v.endsWith(" 汇总")) {
        cell.s = {
          font: { bold: true },
          //   fill: { fgColor: { rgb: "FFD9EAD3" } },  // 浅绿色背景
          //   alignment: { horizontal: "center", vertical: "center" }
        };
      }

      // 表头（第一行）示例样式
      //   if (R === 0) {
      //     cell.s = {
      //       font: { bold: true, color: { rgb: "FFFFFFFF" } },
      //       fill: { fgColor: { rgb: "FF4A86E8" } },  // 蓝色背景
      //       alignment: { horizontal: "center" }
      //     };
      //   }
    }
  }

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, sheetName);
  if (!fs.existsSync(path.dirname(filePath))) {
    fs.mkdirSync(path.dirname(filePath), { recursive: true });
  }
  XLSX.writeFile(wb, filePath);
}

async function main() {
  console.time("writeExcel");
  await run();
  console.timeEnd("writeExcel");
}
main();
