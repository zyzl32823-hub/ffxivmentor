/*
 * excel.js
 * 负责读取 Excel，并把职业、副本、外号整理成统一数据。
 */
function cleanText(value) {
  if (value === null || value === undefined) return "";
  return String(value).trim();
}

function getCellText(sheet, row, col) {
  const address = XLSX.utils.encode_cell({ r: row, c: col });
  const cell = sheet[address];
  return cell && cell.v !== null && cell.v !== undefined ? String(cell.v).trim() : "";
}

function normalizeName(value) {
  return String(value || "").normalize("NFKC").toLowerCase()
    .replace(/[\s\u3000，。！？、；：,.!?;:'"“”‘’（）()【】\[\]{}<>《》·…—_\-]/g, "");
}

function readJobsSheet(workbook) {
  const sheet = workbook.Sheets["Jobs"];
  if (!sheet) throw new Error('找不到名为 "Jobs" 的工作表。');
  const rows = XLSX.utils.sheet_to_json(sheet, { defval: "", raw: false });
  return rows.filter(row => cleanText(row["职业名称"]) && cleanText(row["职能"]))
    .map(row => ({ name: cleanText(row["职业名称"]), role: cleanText(row["职能"]), aliases: [] }));
}

// 扫描第一行的表头文字；整组三列可以移动位置，也可以插入空列。
function readDutiesSheet(workbook) {
  const sheet = workbook.Sheets["Duties"];
  if (!sheet) throw new Error('找不到名为 "Duties" 的工作表。');
  const range = XLSX.utils.decode_range(sheet["!ref"] || "A1:A1");
  const groups = [];
  for (let col = range.s.c; col <= range.e.c - 2; col++) {
    if (getCellText(sheet, range.s.r, col) === "类型" &&
        getCellText(sheet, range.s.r, col + 1) === "副本名" &&
        getCellText(sheet, range.s.r, col + 2) === "等级") {
      groups.push(col);
      col += 2;
    }
  }
  if (!groups.length) throw new Error('Duties 工作表第一行没有找到「类型｜副本名｜等级」表头。');

  const duties = [], warnings = [];
  for (const startCol of groups) {
    for (let row = range.s.r + 1; row <= range.e.r; row++) {
      const type = getCellText(sheet, row, startCol);
      const name = getCellText(sheet, row, startCol + 1);
      const level = getCellText(sheet, row, startCol + 2);
      if (!type && !name && !level) continue;
      if (!name) { warnings.push(`Duties 第 ${row + 1} 行有内容，但没有副本名。`); continue; }
      if (!type || !level) warnings.push(`副本「${name}」缺少${!type ? "类型" : "等级"}资料。`);
      duties.push({ name, level, type, aliases: [] });
    }
  }
  return { duties, warnings, groupCount: groups.length };
}

// Aliases 工作表包含两组独立的对应关系：副本名/外号、职业/外号。
// 通过表头文字定位列，因此调整列位置也不会影响读取。
function readAliasesSheet(workbook, duties, jobs) {
  const sheet = workbook.Sheets["Aliases"];
  if (!sheet) return { warnings: ['没有找到 Aliases 工作表；已按空外号表处理。'], dutyAliasCount: 0, jobAliasCount: 0 };
  const range = XLSX.utils.decode_range(sheet["!ref"] || "A1:A1");
  const headerRow = range.s.r;
  const columns = {};
  for (let col = range.s.c; col <= range.e.c; col++) {
    const title = getCellText(sheet, headerRow, col);
    if (!columns[title]) columns[title] = [];
    if (title) columns[title].push(col);
  }
  const dutyNameCol = (columns["副本名"] || [])[0];
  const jobNameCol = (columns["职业"] || [])[0];
  const aliasCols = columns["外号"] || [];
  // 默认按用户约定的四列顺序：副本名/外号/职业/外号。
  const dutyAliasCol = aliasCols.find(col => dutyNameCol !== undefined && col > dutyNameCol && (jobNameCol === undefined || col < jobNameCol));
  const jobAliasCol = aliasCols.find(col => jobNameCol !== undefined && col > jobNameCol);
  if (dutyNameCol === undefined || dutyAliasCol === undefined || jobNameCol === undefined || jobAliasCol === undefined) {
    throw new Error('Aliases 工作表需要四列表头：「副本名｜外号｜职业｜外号」。请检查表头文字和顺序。');
  }

  const dutiesByName = new Map(duties.map(d => [normalizeName(d.name), d]));
  const jobsByName = new Map(jobs.map(j => [normalizeName(j.name), j]));
  const warnings = [];
  let dutyAliasCount = 0, jobAliasCount = 0;
  for (let row = headerRow + 1; row <= range.e.r; row++) {
    const rowNumber = row + 1;
    const dutyName = getCellText(sheet, row, dutyNameCol);
    const dutyAlias = getCellText(sheet, row, dutyAliasCol);
    const jobName = getCellText(sheet, row, jobNameCol);
    const jobAlias = getCellText(sheet, row, jobAliasCol);

    if (dutyName || dutyAlias) {
      if (!dutyName || !dutyAlias) {
        warnings.push(`Aliases 第 ${rowNumber} 行的副本对应关系缺少${!dutyName ? "副本名" : "外号"}。`);
      } else {
        const duty = dutiesByName.get(normalizeName(dutyName));
        if (!duty) warnings.push(`副本外号「${dutyAlias}」关联的正式名称「${dutyName}」不在 Duties 表中。`);
        else { duty.aliases.push(dutyAlias); dutyAliasCount++; }
      }
    }

    if (jobName || jobAlias) {
      if (!jobName || !jobAlias) {
        warnings.push(`Aliases 第 ${rowNumber} 行的职业对应关系缺少${!jobName ? "职业" : "职业外号（第二个外号列）"}。`);
      } else {
        const job = jobsByName.get(normalizeName(jobName));
        if (!job) warnings.push(`职业外号「${jobAlias}」关联的正式职业「${jobName}」不在 Jobs 表中。`);
        else { job.aliases.push(jobAlias); jobAliasCount++; }
      }
    }
  }
  return { warnings, dutyAliasCount, jobAliasCount };
}

function findDuplicates(items) {
  const seen = new Set(), duplicates = new Set();
  for (const item of items) {
    const key = normalizeName(item.name);
    if (seen.has(key)) duplicates.add(item.name);
    seen.add(key);
  }
  return [...duplicates];
}

function parseWorkbook(workbook) {
  const jobs = readJobsSheet(workbook);
  const dutyResult = readDutiesSheet(workbook);
  const aliasResult = readAliasesSheet(workbook, dutyResult.duties, jobs);
  return {
    jobs,
    duties: dutyResult.duties,
    dutyGroupCount: dutyResult.groupCount,
    dutyAliasCount: aliasResult.dutyAliasCount,
    jobAliasCount: aliasResult.jobAliasCount,
    warnings: [...dutyResult.warnings, ...aliasResult.warnings],
    duplicateJobs: findDuplicates(jobs),
    duplicateDuties: findDuplicates(dutyResult.duties)
  };
}
