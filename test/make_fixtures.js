const XLSX = require('D:/ljx121/GitHub上传-正确版/vendor/xlsx.js');
const fs = require('fs');

function save(wb, file) {
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  fs.writeFileSync(file, buf);
}

/* 1) 考勤统计结果样例：30 条工时异常 + 15 条正常 */
const hdr = ['SHRid', '姓名', '蝶城', '战图项目名称', '月份', '计薪天数', '应服务工时', '实际服务工时', '中心城市', '所属城市'];
const rows = [hdr];
for (let i = 1; i <= 45; i++) {
  const id = 'WY' + String(1000 + i);
  const abnormal = i <= 30;
  rows.push([
    id, '测试' + i + '号', '宁波湖翠蝶城', '宁波湖翠花园项目', '2026-11',
    abnormal ? 0 : 22, abnormal ? 0 : 176, abnormal ? 48 : 176,
    '宁波', '宁波'
  ]);
}
const wb = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), '考勤统计');
save(wb, 'D:/ljx121/GitHub上传-正确版/test/统计-异常样例.xlsx');

/* 2) 花名册：60 人，前 30 人与统计结果重叠 */
const rh = ['员工编码', '员工姓名', '蝶城', '项目', '入职日期', '离职日期'];
const rr = [rh];
for (let i = 1; i <= 60; i++) {
  rr.push(['WY' + String(1000 + i), '测试' + i + '号', '宁波湖翠蝶城', '宁波湖翠花园项目', '2024-01-01', '']);
}
const wb2 = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(wb2, XLSX.utils.aoa_to_sheet(rr), '花名册');
save(wb2, 'D:/ljx121/GitHub上传-正确版/test/统计-花名册样例.xlsx');
console.log('ok');
