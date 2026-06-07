const express = require('express');
const multer = require('multer');
const XlsxPopulate = require('xlsx-populate');
const path = require('path');
const fs = require('fs');

const app = express();
const upload = multer({ dest: 'uploads/' });

if (!fs.existsSync('uploads')) fs.mkdirSync('uploads');
if (!fs.existsSync('result')) fs.mkdirSync('result');

app.get('/', (req, res) => {
  res.sendFile(path.join(__dirname, 'index.html'));
});

app.post('/upload', upload.single('excel'), async (req, res) => {
  try {
    const workbook = await XlsxPopulate.fromFileAsync(req.file.path);
    const sheet = workbook.sheet(0);
    const results = [];
    let row = 2;
    while (sheet.cell(`A${row}`).value()) {
      const name = sheet.cell(`A${row}`).value();
      const s1 = Number(sheet.cell(`B${row}`).value()) || 0;
      const s2 = Number(sheet.cell(`C${row}`).value()) || 0;
      const s3 = Number(sheet.cell(`D${row}`).value()) || 0;
      const total = s1 + s2 + s3;
      const avg = (total / 3).toFixed(1);
      results.push({ name, s1, s2, s3, total, avg });
      row++;
    }
    results.sort((a, b) => b.total - a.total);
    results.forEach((r, i) => r.rank = i + 1);

    const newWb = await XlsxPopulate.fromBlankAsync();
    const ws = newWb.sheet(0);
    ws.cell('A1').value('名前');
    ws.cell('B1').value('国語');
    ws.cell('C1').value('数学');
    ws.cell('D1').value('英語');
    ws.cell('E1').value('合計');
    ws.cell('F1').value('平均');
    ws.cell('G1').value('順位');
    results.forEach((r, i) => {
      const r2 = i + 2;
      ws.cell(`A${r2}`).value(r.name);
      ws.cell(`B${r2}`).value(r.s1);
      ws.cell(`C${r2}`).value(r.s2);
      ws.cell(`D${r2}`).value(r.s3);
      ws.cell(`E${r2}`).value(r.total);
      ws.cell(`F${r2}`).value(Number(r.avg));
      ws.cell(`G${r2}`).value(r.rank);
    });

    const outPath = `result/result_${Date.now()}.xlsx`;
    await newWb.toFileAsync(outPath);

    const rows = results.map(r =>
      `<tr><td>${r.rank}</td><td>${r.name}</td><td>${r.s1}</td><td>${r.s2}</td><td>${r.s3}</td><td>${r.total}</td><td>${r.avg}</td></tr>`
    ).join('');

    res.send(`<!DOCTYPE html><html lang="ja"><head><meta charset="UTF-8">
<title>集計結果</title>
<style>
body{font-family:sans-serif;max-width:700px;margin:40px auto;background:#f5f5f5;}
h1{color:#333;}
table{width:100%;border-collapse:collapse;background:#fff;}
th{background:#4CAF50;color:#fff;padding:10px;}
td{padding:10px;border-bottom:1px solid #ddd;text-align:center;}
tr:hover{background:#f1f1f1;}
.btn{display:inline-block;margin-top:20px;padding:10px 20px;background:#2196F3;color:#fff;text-decoration:none;border-radius:4px;}
</style></head><body>
<h1>📊 集計結果</h1>
<table><tr><th>順位</th><th>名前</th><th>国語</th><th>数学</th><th>英語</th><th>合計</th><th>平均</th></tr>
${rows}</table>
<a class="btn" href="/${outPath}">📥 結果をExcelでダウンロード</a>
<br><a class="btn" style="background:#888;margin-top:10px;" href="/">← 戻る</a>
</body></html>`);

  } catch (e) {
    res.status(500).send('エラー: ' + e.message);
  }
});

app.use('/result', express.static('result'));

app.listen(3000, () => console.log('起動中 → http://localhost:3000'));
