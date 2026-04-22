# Google Sheets Integration — Saved for Later

## Context

The quiz captures: first name, email, result archetype, and the exact answer text for each of the 10 questions (Q1–Q10). Q4 is multi-select (answers joined with "; "), Q9 is a ranking (stored as "1. Answer; 2. Answer; 3. Answer").

The Google Sheet: https://docs.google.com/spreadsheets/d/1TxPtpiMD2jiGWc2E7RdzUgZY9C0EYZnujPgOWD6HO00/edit?gid=0#gid=0

The deployed Apps Script URL: https://script.google.com/macros/s/AKfycbyCN_LX-tZ2YoVWZck_ioomM-wx3fFj6ebh9csB9RL2-4PdH0kknPwPasGBlEo37qb1sg/exec

---

## Step 1 — Apps Script (paste into Extensions → Apps Script)

```javascript
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

    if (sheet.getLastRow() === 0) {
      sheet.appendRow([
        'Timestamp','First Name','Email','Result',
        'Q1','Q2','Q3','Q4','Q5','Q6','Q7','Q8','Q9','Q10'
      ]);
    }

    const a = data.answers || {};
    sheet.appendRow([
      new Date().toLocaleString('en-GB'),
      data.firstname || '',
      data.email || '',
      data.result || '',
      a.Q1||'', a.Q2||'', a.Q3||'', a.Q4||'',
      a.Q5||'', a.Q6||'', a.Q7||'', a.Q8||'',
      a.Q9||'', a.Q10||''
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({status:'ok'}))
      .setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService
      .createTextOutput(JSON.stringify({status:'error',message:err.toString()}))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet() {
  return ContentService.createTextOutput('OK');
}
```

After pasting: **Deploy → Manage deployments → edit → set version to "New version"**. The URL stays the same.

---

## Step 2 — Quiz-side code additions

### 2a. Global variables (add alongside the other globals)

```js
let userEmail = '';
const SHEET_URL = 'https://script.google.com/macros/s/AKfycbyCN_LX-tZ2YoVWZck_ioomM-wx3fFj6ebh9csB9RL2-4PdH0kknPwPasGBlEo37qb1sg/exec';
const answers = {}; // records answer text per question
```

### 2b. Capture email in submitEmail()

```js
userEmail = email; // add after: userFirstName = firstname;
```

### 2c. Capture answer text in nextQuestion() — replace the existing if/else block

```js
if (qNum === 4) {
  const group = document.getElementById('q4-options');
  const selected = Array.from(group.querySelectorAll('.answer-option.selected'));
  selected.forEach((el, idx) => {
    scores[el.dataset.val] += idx === 0 ? 2 : 1;
  });
  answers['Q4'] = selected.map(el => el.querySelector('.answer-text').textContent.trim()).join('; ');
} else if (qNum === 9) {
  const group = document.getElementById('q9-options');
  const rankMap = { 1: 3, 2: 2, 3: 1 };
  const ranked = [];
  group.querySelectorAll('.rank-option.ranked').forEach(el => {
    const rank = parseInt(el.querySelector('.rank-number').textContent);
    const val = el.dataset.val;
    if (rankMap[rank]) scores[val] += rankMap[rank];
    if (val === 'AO' && rank <= 2) aoRankTop2 = true;
    ranked.push({ rank, text: el.querySelector('.rank-text').textContent.trim() });
  });
  ranked.sort((a, b) => a.rank - b.rank);
  answers['Q9'] = ranked.map(r => r.rank + '. ' + r.text).join('; ');
} else {
  const group = document.getElementById('q' + qNum + '-options');
  const selected = group.querySelector('.answer-option.selected');
  if (!selected) return;
  const val = selected.dataset.val;
  scores[val] += 2;
  if (val === 'AO') aoSingleCount++;
  answers['Q' + qNum] = selected.querySelector('.answer-text').textContent.trim();
}
```

### 2d. Fire-and-forget POST in showResults() — add after currentPrimary = primary

```js
if (SHEET_URL) {
  fetch(SHEET_URL, {
    method: 'POST',
    mode: 'no-cors',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      firstname: userFirstName,
      email: userEmail,
      result: primary.name,
      answers: answers
    })
  }).catch(() => {});
}
```

### 2e. Reset answers in restartQuiz()

```js
Object.keys(answers).forEach(k => delete answers[k]);
```
