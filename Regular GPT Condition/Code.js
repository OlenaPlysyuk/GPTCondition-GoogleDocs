 
// Constants

const API_KEY = PropertiesService.getScriptProperties().getProperty('OPENAI_KEY');
const MODEL_TYPE = "gpt-4o-mini";



// ------------------------------  CHAT HISTORY HELPERS  ------------------------------

function loadHistory_() {
 const raw = PropertiesService.getDocumentProperties().getProperty('CHAT_HISTORY');
 return raw ? JSON.parse(raw) : [];
}
function saveHistory_(h) {
 PropertiesService.getDocumentProperties().setProperty('CHAT_HISTORY', JSON.stringify(h));
}

// ------------------------------  CORE OPENAI CALL  ------------------------------

function formatAsPoem_(text) {
  // Already split into lines?
  if (/\n/.test(text)) return text;

  // 1) Split by . ? ! when followed by uppercase letter or quotes
  let byPunct = text.replace(/([.?!])\s+(?=[A-ZА-ЯІЇЄ"“‘])/g, '$1\n');
  let lines = byPunct.split('\n');
  if (lines.length >= 4 && lines.length <= 6) {
    return byPunct.replace(/\n{2,}/g, '\n');
  }

  // 2) If punctuation split did not give enough lines — split by commas (only first 4 commas)
  let commaCount = 0;
  let byComma = text.replace(/,(\s+)/g, (m, sp) => {
    commaCount++;
    return commaCount <= 4 ? ',\n' : ',' + sp;
  });

  return byComma.replace(/\n{2,}/g, '\n');
}

function callOpenAI_(userText, insertIntoDoc) {
  let hist = loadHistory_();

  hist.push({ role: 'user', content: userText });
  if (hist.length > 50) hist = hist.slice(-50);

  const payload = {
    model: MODEL_TYPE,
    messages: hist,
    temperature: 0.5,
    max_tokens: 256 // maximum number of tokens for the model's reply
  };

  const resp = UrlFetchApp.fetch('https://api.openai.com/v1/chat/completions', {
    method:      'post',
    contentType: 'application/json',
    headers:     { Authorization: 'Bearer ' + API_KEY },
    payload:     JSON.stringify(payload)
  });

  const replyRaw = JSON.parse(resp.getContentText()).choices[0].message.content.trim();

  // Enable formatting only when user asked for a poem/limerick
  // or when the model's reply clearly looks like a poem
  const looksLikePoem =
    /\b(limerick|rhyme|poem|verse|вірш|лімерик|рима)\b/i.test(userText) ||
    /\b(limerick|rhyme|poem|verse|вірш|лімерик|рима)\b/i.test(replyRaw);

  const reply = looksLikePoem ? formatAsPoem_(replyRaw) : replyRaw;

  hist.push({ role: 'assistant', content: reply });
  saveHistory_(hist);

  logToSheet('user_prompt', userText);
  logToSheet('assistant_reply', reply);

  if (insertIntoDoc) {
    // In Google Docs \n creates a line break within a single paragraph.
    // If you want separate paragraphs — append each line separately:
    const body = DocumentApp.getActiveDocument().getBody();
    reply.split('\n').forEach(line => body.appendParagraph(line).setItalic(true));
  }

  return reply;
}




// ------------------------------  SIDEBAR  ------------------------------

function showSidebar() {
 const html = HtmlService.createHtmlOutputFromFile('Sidebar').setTitle('LimerickTool');
 DocumentApp.getUi().showSidebar(html);
}
function processPromptInsert(prompt) { if (prompt) callOpenAI_(prompt, true); }
function processPromptShow(prompt)   { return prompt ? callOpenAI_(prompt, false) : ''; }


// ------------------------------  SELECTION HELPER  ------------------------------

function _extractSelectionPlainText_() {
 const sel = DocumentApp.getActiveDocument().getSelection();
 if (!sel) return null;
 const txtArr = [];
 sel.getRangeElements().forEach(re => {
   const el = re.getElement();
   if (!el.editAsText) return;
   const t    = el.asText();
   const full = t.getText();
   let sOff = re.getStartOffset();
   let eOff = re.getEndOffsetInclusive();
   if (sOff === -1 || eOff === -1) { sOff = 0; eOff = full.length - 1; }
   txtArr.push(full.substring(sOff, eOff + 1));
 });
 return txtArr.join('\n');
}


// ------------------------------  PROMPT HELPERS  ------------------------------

function generatePromptFromSelection() {
 const ui    = DocumentApp.getUi();
 const plain = _extractSelectionPlainText_();
 if (!plain) return ui.alert('Please select some text first.');
 callOpenAI_(plain.trim(), true);
}

function clearChat() {
 PropertiesService.getDocumentProperties().deleteProperty('CHAT_HISTORY');
 DocumentApp.getUi().alert('Chat history cleared.');
}

function getChatHistory() {
  const raw = PropertiesService.getDocumentProperties().getProperty('CHAT_HISTORY');
  const hist = raw ? JSON.parse(raw) : [];
  return hist.filter(e => e.role === 'user' || e.role === 'assistant');
}

// ------------------------------  onOpen MENU  ------------------------------

function onOpen() {
 DocumentApp.getUi()
   .createMenu('Limericks Tool')
     .addItem('Open chat sidebar',           'showSidebar')
     .addSeparator()
     .addToUi();
   
    
}

// ------------------------------  SINGLE-WORD RHYME LOOKUP  ------------------------------

function findRhymes(word) {
 if (!word) return [];

 try {
  const url   = 'https://api.datamuse.com/words?rel_rhy=' +
                encodeURIComponent(word.toLowerCase()) +
               '&max=50';
   const resp  = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  const items = JSON.parse(resp.getContentText()) || [];

   // Extracting words & filter
  const seen = new Set();
   const rhymes = [];
   items.forEach(it => {
     const w = (it.word || '').trim();
     if (w && !w.includes(' ') && !seen.has(w)) {
       seen.add(w);
       rhymes.push(w);
     }
   });

   logToSheet('rhyme_lookup', { word: word, result: rhymes });
 return rhymes;
 } catch (e) {
   return [];
}
 }

// ------------------------------  SAVING LOGS  ------------------------------

function logToSheet(actionType, payload) {
 const sheet = SpreadsheetApp.openById('ENTER YOUR ID HERE').getSheetByName('ChatLog');
 sheet.appendRow([new Date(), actionType, JSON.stringify(payload)]);
}

// ------------------------------  END  ------------------------------


