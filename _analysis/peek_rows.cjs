const XLSX = require('../etl-generation-tool/node_modules/xlsx');
const [path, n = '14', sheetIdx = '0'] = process.argv.slice(2);
const wb = XLSX.readFile(path);
const name = wb.SheetNames[Number(sheetIdx)];
console.log('sheets:', wb.SheetNames.join(' | '));
const aoa = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: '', raw: false });
console.log('=====', name, aoa.length);
aoa.slice(0, Number(n)).forEach((row, i) => {
  const vals = row.map((v, c) => [c + 1, String(v).slice(0, 24)]).filter(([, v]) => v !== '').slice(0, 14);
  console.log(i + 1, JSON.stringify(vals));
});
