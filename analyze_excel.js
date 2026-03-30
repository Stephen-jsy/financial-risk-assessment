const XLSX = require('xlsx');
const path = require('path');
const fs = require('fs');

// 读取Excel文件
const workbook = XLSX.readFile('public/wanfeng_aowei.xlsx');

console.log('=== Excel文件分析 ===\n');

// 输出所有工作表名称
console.log('📋 工作表列表:');
console.log(workbook.SheetNames);
console.log('');

// 分析每个工作表
workbook.SheetNames.forEach((sheetName, index) => {
  console.log(`\n=== 工作表 ${index + 1}: ${sheetName} ===`);
  
  const worksheet = workbook.Sheets[sheetName];
  
  // 获取数据范围
  const range = XLSX.utils.decode_range(worksheet['!ref'] || 'A1:A1');
  console.log(`数据范围: ${worksheet['!ref']}`);
  console.log(`行数: ${range.e.r + 1}, 列数: ${range.e.c + 1}`);
  
  // 将工作表转换为JSON（数组的数组格式，保留所有行）
  const data = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
  
  console.log('\n📊 前10行数据:');
  data.slice(0, 10).forEach((row, rowIndex) => {
    console.log(`行 ${rowIndex + 1}:`, JSON.stringify(row));
  });
  
  // 检测可能的标题行（通常在第一行）
  if (data.length > 0) {
    console.log('\n📝 可能的字段名称:');
    console.log(JSON.stringify(data[0]));
  }
  
  // 检测数据类型
  console.log('\n🔍 数据样本分析（前20个非空单元格）:');
  let sampleCount = 0;
  for (let r = 0; r < Math.min(data.length, 30); r++) {
    for (let c = 0; c < Math.min(data[r]?.length || 0, 30); c++) {
      if (data[r][c] !== undefined && data[r][c] !== '' && data[r][c] !== null) {
        const cell = data[r][c];
        const type = typeof cell;
        const isNum = !isNaN(cell) && cell !== '';
        const isString = typeof cell === 'string';
        console.log(`  [${r},${c}]="${cell}" (类型:${type}, 数字:${isNum}, 字符串:${isString})`);
        sampleCount++;
        if (sampleCount >= 20) break;
      }
    }
    if (sampleCount >= 20) break;
  }
  
  // 尝试识别列类型
  console.log('\n📈 列类型识别:');
  if (data.length > 1) {
    const colCount = Math.max(...data.map(row => row?.length || 0));
    for (let c = 0; c < colCount; c++) {
      const values = data.slice(1).map(row => row[c]).filter(v => v !== undefined && v !== '');
      const numericCount = values.filter(v => !isNaN(v) && v !== '').length;
      const percentCount = values.filter(v => typeof v === 'string' && v.includes('%')).length;
      const hasYear = values.filter(v => typeof v === 'string' && /^\d{4}/.test(v)).length;
      console.log(`  列 ${c}: 样本数=${values.length}, 数字=${numericCount}, 百分比=${percentCount}, 年份=${hasYear}, 示例=${values.slice(0, 3).join(', ')}`);
    }
  }
  
  // 保存完整数据到JSON文件
  const fullData = data.map(row => row.map(cell => {
    if (cell === undefined) return null;
    if (typeof cell === 'string' && cell.trim() === '') return null;
    return cell;
  }));
  
  const jsonFileName = `sheet_${index}_${sheetName}.json`;
  fs.writeFileSync(`public/${jsonFileName}`, JSON.stringify(fullData, null, 2));
  console.log(`\n💾 完整数据已保存到: public/${jsonFileName}`);
});

console.log('\n=== 分析完成 ===');
