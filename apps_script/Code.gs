const ACCOUNTS_TAXONOMY_ = Object.freeze({
  "Acessórios": "#E8DCF5",
  "Alimentação": "#F8E7A3",
  "Assinaturas": "#D7EAD9",
  "Beleza": "#F8D4E4",
  "Cabelo": "#ECD4F0",
  "Casa": "#EADCCD",
  "Combustível": "#FCE8C5",
  "Educação": "#D3DEF8",
  "Encargos": "#F4CCCC",
  "Farmácia": "#D5EEE8",
  "Lazer": "#FFDBB8",
  "Livros": "#DCE1F0",
  "Outros": "#E8E8E8",
  "Presentes": "#F6CED0",
  "Roupas": "#CCDFF2",
  "Saúde": "#CBE6C2",
  "Tempo de qualidade": "#EBC5D5",
  "Uber": "#DBDDE2",
  "Viagem": "#C9E9E9",
  "Receita": "#D1EBD9",
  "Salário": "#B8DFCA",
  "Terceiros": "#DED5F4",
  "Revisar": "#FCE1DA"
});
const ACCOUNTS_CHART_COLORS_ = Object.freeze({
  "Acessórios": "#BFA3E2",
  "Alimentação": "#F4C95D",
  "Assinaturas": "#8ECDB7",
  "Beleza": "#E78CB9",
  "Cabelo": "#C38CCE",
  "Casa": "#E3B88F",
  "Combustível": "#F1A85B",
  "Educação": "#8FADE4",
  "Encargos": "#E47883",
  "Farmácia": "#74C8C1",
  "Lazer": "#F3AD82",
  "Livros": "#A4A0D8",
  "Outros": "#BDC8D5",
  "Presentes": "#F29FAE",
  "Roupas": "#7EB6D9",
  "Saúde": "#A6CE81",
  "Tempo de qualidade": "#D596B5",
  "Uber": "#8DA2C3",
  "Viagem": "#7DCDD5",
  "Receita": "#8ECFA0",
  "Salário": "#5AB59D",
  "Terceiros": "#BAACE8",
  "Revisar": "#EFA08E"
});
/** Automação vinculada à planilha Accounts. Não envia dados a serviços externos. */
const MONTHS_ = ['Jan', 'Fev', 'Mar', 'Abr', 'Mai', 'Jun', 'Jul', 'Ago', 'Set', 'Out', 'Nov', 'Dez'];
const MONTH_PATTERN_ = /^(Jan|Fev|Mar|Abr|Mai|Jun|Jul|Ago|Set|Out|Nov|Dez) \d{2}$/;

function hasApprovedLayout_(sheet) {
  if(typeof sheet.getParent==='function')return monthHead_(sheet)[0]==='accounts-layout-v1';
  return sheet.getMaxColumns() >= 205 && sheet.getRange('GW1').getValue() === 'accounts-layout-v1';
}

function schemaV2_(sheet) {
  if (typeof sheet.getParent!=='function'&&sheet.getMaxColumns()<205)return null;
  const raw = typeof sheet.getParent==='function'?monthHead_(sheet)[5]:sheet.getRange('GW6').getValue();
  if (!raw || typeof raw !== 'string' || raw[0] !== '{') return null;
  const config = JSON.parse(raw);
  return config.version === 2 ? config : null;
}

function approvedEntryBlocks_(sheet) {
  if(typeof sheet.getParent==='function')return nativeBlocks_(nativeSheet_(sheet.getParent(),sheet.getSheetId()),schemaV2_(sheet));
  const last=sheet.getLastRow();
  const markers=sheet.getRange('GW1:GW'+last).getValues().flat();
  const ends=[];markers.forEach((x,i)=>{if(x==='FIM CONTROLE')ends.push(i);});
  if(ends.length!==3)throw new Error('Limites do layout mensal incompletos.');
  const schema=schemaV2_(sheet),revised=markers[1]==='experience-20261130';
  const cols=[121,147,181],headers={};
  cols.forEach(col=>{
    sheet.getRange(1,col,last,4).getValues().forEach((r,i)=>{
      if(r[0]!=='Descrição')return;
      const kind=col===181?'receita':col===147?'fixas':r[1]==='Parcela'?'cartão':'pix';
      if(!headers[kind])headers[kind]=i+1;
    });
  });
  const shapes=[
    [0,181,205,182,183,204,185,'receita'],
    [1,121,145,123,122,144,124,'pix'],
    [1,147,171,149,148,170,151,'fixas'],
    [2,121,184,revised?124:149,122,revised?136:134,revised?148:173,'cartão']];
  return shapes.map(([band,column,rightmost,amount,category,id,date,kind])=>{
    const header=headers[kind];
    if(!header)throw new Error('Cabeçalho mensal ausente: '+kind);
    if(schema && kind==='cartão'){category=schema.categoryColumn;amount=schema.amountColumn;id=schema.idColumn;date=schema.dateColumn;}
    let end=ends[band];
    // The native table can grow into the marker row after typing below it.
    const boundary=sheet.getRange(end+1,column,1,Math.max(amount-column+1,1)).getValues()[0];
    if(boundary[0]!=='' || (kind==='receita' && typeof boundary[amount-column]==='number'))end++;
    return {start:header-2,first:header+1,end,column,rightmost,amount,category,id,
      origin:kind==='cartão'?(revised?128:126):column+12,date,description:column,kind};
  });
}

/** Persist every pasted row before optional history work can reach the simple-trigger deadline. */
function assignEditedIds_(sheet, range, blocks) {
  let wrote = false;
  for (const block of blocks) {
    if (range.getColumn() > block.rightmost || range.getLastColumn() < block.column) continue;
    const first = Math.max(block.first, range.getRow());
    const last = Math.min(block.end, range.getLastRow());
    if (first > last) continue;
    const rows = sheet.getRange(first, block.column, last - first + 1,
      Math.max(block.id, block.amount) - block.column + 1).getValues();
    let changed = false;
    const ids = rows.map(row => {
      let id = row[block.id - block.column];
      if (!id && (row[block.description - block.column] || (block.kind === 'receita' && Number.isFinite(row[block.amount - block.column]) && row[block.amount - block.column] !== 0)) &&
          typeof row[block.amount - block.column] === 'number') {
        id = 'JU-' + Utilities.getUuid();
        changed = true;
      }
      return [id];
    });
    if (changed) {
      sheet.getRange(first, block.id, ids.length, 1).setValues(ids);
      wrote = true;
      console.log('Accounts: identidade persistida em ' + ids.length + ' linha(s), bloco ' + block.kind);
    }
  }
  // Caller flushes once after all edit writes, never once per block.
}

/** Descobre blocos pelos mesmos marcadores usados pela exportação CA2. */
function entryBlocks_(sheet) {
  if (hasApprovedLayout_(sheet)) return approvedEntryBlocks_(sheet);
  const sections = {
    'RECEITAS DO MÊS': [2, 4, 5, 25, 'receita'],
    'DESPESAS FIXAS': [2, 4, 6, 25, 'fixas'],
    'GASTOS CARTÃO': [2, 5, 4, 25, 'cartão'],
    'GASTOS PIX': [52, 55, 54, 75, 'pix'],
  };
  const size = sheet.getLastRow();
  const ranges = sheet.getRangeList(['B1:B' + size, 'AZ1:AZ' + size]).getRanges();
  const blocks = [];
  ranges.forEach((range, side) => {
    let active;
    range.getDisplayValues().forEach(([label], offset) => {
      const row = offset + 1;
      if (sections[label] && sections[label][0] === range.getColumn()) {
        if (active) active.end = row - 1;
        const [column, amount, category, id, kind] = sections[label];
        active = {start: row, first: row + 1, end: size, column, rightmost: id + 1,
          amount, category, id, origin: column + 12, date: column, description: column + 1, kind};
        blocks.push(active);
      } else if (active && label === 'FIM CONTROLE') {
        active.end = row - 1;
        active = null;
      } else if (active && row < active.start + 9 && ['Data', 'Vencimento'].includes(label)) {
        active.first = row + 1;
      }
    });
    if (side === 1 && active) {
      const income = blocks.find(block => block.kind === 'receita');
      if (income) active.end = income.end;
    }
  });
  return blocks;
}

/** Gatilho simples para edição manual. A API atribui identidade no próprio lote. */
function onEdit(e) {
  if (!e || !e.range || !MONTH_PATTERN_.test(e.range.getSheet().getName())) return;
  const installed = e.accountsInstalled || e.triggerUid;
  if (!installed && PropertiesService.getDocumentProperties()
      .getProperty('ACCOUNTS_INSTALLED_EDIT') === 'ready') return;
  const lock = LockService.getDocumentLock();
  if (installed) lock.waitLock(180000);
  else if (!lock.tryLock(4000)) return;
  try {
    const sheet = e.range.getSheet();
    let range = e.range;
    const blocks = entryBlocks_(sheet);
    range=applyFixedProxyEdit_(sheet,range,blocks)||range;
    console.log('Accounts: edição em ' + sheet.getName() + '!' + range.getA1Notation());
    assignEditedIds_(sheet, range, blocks);
    const v2 = schemaV2_(sheet);
    if (v2) { maintainV2Categories_(sheet, range, blocks); validateEditedInstallments_(sheet, range, blocks); }
    const touches = col => range.getColumn() <= col && range.getLastColumn() >= col;
    const timeZone = sheet.getParent().getSpreadsheetTimeZone();
    let history,historyIndex;
    let needsCapacity = false;
    for (const block of blocks) {
      if (range.getColumn() > block.rightmost || range.getLastColumn() < block.column) continue;
      const first = Math.max(block.first, range.getRow());
      const last = Math.min(block.end, range.getLastRow());
      if (first > last) continue;
      const edited = sheet.getRange(first, block.column, last - first + 1,
        Math.max(block.id, block.date) - block.column + 1).getValues();
      const checkDuplicates=touches(block.description)||touches(block.amount)||touches(block.date);
      const notes=checkDuplicates?sheet.getRange(first,block.category,last-first+1,1).getNotes():null;
      let notesChanged=false;
      for (let index = 0; index < edited.length; index++) {
        const row = edited[index];
        const description = row[block.description - block.column];
        const amount = row[block.amount - block.column];
        if (block.kind === 'receita' && typeof amount === 'number' && Number.isFinite(amount) && amount !== 0 && block.end - (first + index) < 5) needsCapacity = true;
        if (!description || typeof amount !== 'number' || !Number.isFinite(amount)) continue;
        const position = first + index;
        if (block.end - position < 5) needsCapacity = true;
        let id = row[block.id - block.column];
        if (!id) {
          id = 'JU-' + Utilities.getUuid();
          sheet.getRange(position, block.id).setValue(id);
        }
        if (block.kind === 'receita') continue;
        const existing = row[block.category - block.column];
        const category = !v2?sheet.getRange(position, block.category):null;
        const writingDetails = touches(block.description) || touches(block.amount);
        const explicitChoice = touches(block.category) && existing;
        const day = checkDuplicates?dayKey_(row[block.date - block.column], timeZone):'';
        const needsSuggestion = !v2 && writingDetails && !explicitChoice && (!existing || existing === 'Revisar');
        if (!needsSuggestion && !day) continue;
        if (history === undefined){history = history_(sheet.getParent());historyIndex=duplicateIndex_(history,timeZone);}
        const suggestion = needsSuggestion ? suggestedCategory_(history, description) : '';
        if (writingDetails && !explicitChoice && (!existing || existing === 'Revisar') && suggestion) {
          category.setValue(suggestion);
        }
        if (day) {
          const identity = row[block.origin - block.column] || id;
          const candidates=historyIndex.get(day+'|'+normalize_(description)+'|'+(block.kind==='fixas'?'@fixed':normalize_(block.kind)))||[];
          const matches=candidates.filter(item=>Math.abs(item[5]-amount)<0.005&&item[7]!==identity);
          const warning = 'Accounts: possível duplicidade. Confira antes de corrigir ou cancelar.';
          const note=notes[index][0];
          if(matches.length&&!note){notes[index][0]=warning;notesChanged=true;}
          if(!matches.length&&note===warning){notes[index][0]='';notesChanged=true;}
        }
      }
      if(notesChanged)sheet.getRange(first,block.category,last-first+1,1).setNotes(notes);
    }
    if (needsCapacity) maintainSheetCapacity_(sheet, range);
    SpreadsheetApp.flush();
    ensureLateralDashboards_(sheet.getParent(),sheet);
  } finally {
    lock.releaseLock();
  }
}

/** Installable edit allows cloud recalculation to complete beyond the 30-second simple limit. */
function handleInstalledEdit(e) {
  if (!e || !e.range) return;
  e.accountsInstalled = true;
  try { onEdit(e); recordAutomationEvent_('edit',e.range.getSheet(),'OK'); }
  catch(error) { recordAutomationEvent_('edit',e.range.getSheet(),'ERRO: '+String(error.message).slice(0,180)); throw error; }
}

function history_(book) {
  const base = book.getSheetByName('_BASE');
  if (!base || base.getLastRow() < 2) return [];
  return base.getRange(2, 2, base.getLastRow() - 1, 13).getValues()
    .filter(row => row[2] && row[8] !== 'Cancelado')
    .map(row => [row[0], row[1], row[2], row[4], normalize_(row[3]), row[5], row[8], row[12]]);
}

function duplicateIndex_(history,timeZone){
  const index=new Map();
  for(const item of history){if(item[6]==='Cancelado')continue;const day=dayKey_(item[0],timeZone);if(!day)continue;
    for(const kind of new Set([item[4],...(item[3]==='Sim'?['@fixed']:[])])){const key=day+'|'+normalize_(item[1])+'|'+kind;if(!index.has(key))index.set(key,[]);index.get(key).push(item);}
  }
  return index;
}

function dayKey_(value, timeZone) {
  if (value instanceof Date) return Utilities.formatDate(value, timeZone, 'yyyy-MM-dd');
  if (typeof value !== 'number' || !Number.isFinite(value)) return '';
  return new Date(Date.UTC(1899, 11, 30) + Math.floor(value) * 86400000).toISOString().slice(0, 10);
}

function suggestedCategory_(history, description) {
  const target = normalize_(description);
  if (!target || target.length < 4) return '';
  const exact = new Set(history.filter(row => normalize_(row[1]) === target &&
    row[2] !== 'Revisar' && !['Receita', 'Salário', 'Terceiros'].includes(row[2]))
    .map(row => canonicalCategory_(row[2])));
  return exact.size === 1 ? exact.values().next().value : '';
}

function canonicalCategory_(name) {
  const names = {'uber': 'Uber', 'produtos de beleza': 'Beleza', 'presente': 'Presentes',
    'saidas': 'Lazer', 'tempo qualidade': 'Tempo de qualidade', 'qualidade de vida': 'Tempo de qualidade',
    'outros que usaram': 'Terceiros'};
  if (['transporte','utilizavel','variavel','fixas','categorias'].includes(normalize_(name))) return 'Revisar';
  const alias = names[normalize_(name)];
  return alias || Object.keys(ACCOUNTS_TAXONOMY_).find(k => normalize_(k) === normalize_(name)) || 'Revisar';
}

function normalize_(value) {
  return String(value || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .toLowerCase().replace(/(?:^|[^0-9A-Za-z/])\d{1,3}\/\d{1,3}(?=$|[^0-9A-Za-z/])/g, ' ')
    .replace(/[^a-z0-9]+/g, ' ').trim();
}

/** Gatilho mensal autorizado: garante o ano seguinte a partir de novembro. */
function ensureNextYear() {
  const now = new Date();
  if (now.getMonth() < 10) return;
  ensureYear_(now.getFullYear() + 1);
}

function ensureYear_(year) {
  if (year < 2027 || year > 2099) throw new Error('Ano fora do intervalo permitido.');
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const book = SpreadsheetApp.getActiveSpreadsheet();
    const model = book.getSheetByName('MODELO MÊS');
    const periods = book.getSheetByName('_PERIODOS');
    if (!model || !periods) throw new Error('Modelo ou _PERIODOS ausente.');
    const registered = new Set(periods.getRange(2, 1, Math.max(periods.getLastRow() - 1, 1), 1)
      .getValues().flat().filter(Boolean));
    const missing=MONTHS_.filter(monthName=>!book.getSheetByName(monthName+' '+String(year).slice(-2))).length;
    assertCellBudget_(book,missing*model.getMaxRows()*model.getMaxColumns());
    MONTHS_.forEach((monthName, offset) => {
      const name = monthName + ' ' + String(year).slice(-2);
      let sheet = book.getSheetByName(name);
      if (!sheet) {
        sheet = model.copyTo(book).setName(name);
        invalidateNative_();
        sheet.createTextFinder('SLOT-').matchCase(true).matchFormulaText(false)
          .replaceAllWith('SLOT-' + year + '-' + String(offset + 1).padStart(2, '0') + '-');
        sheet.createTextFinder('#gid='+model.getSheetId()).matchFormulaText(true)
          .replaceAllWith('#gid='+sheet.getSheetId());
        sheet.collapseAllRowGroups();
        sheet.showSheet();
        const approved = hasApprovedLayout_(sheet);
        if (!approved && sheet.getMaxRows() < 1000) {
          sheet.insertRowsAfter(sheet.getMaxRows(), 1000 - sheet.getMaxRows());
        }
        const date = new Date(year, offset, 1);
        const dateCells = approved ? ['AZ3'] :
          ['AZ3', 'O30:O31', 'BM30:BM33', 'O90:O92', 'O152:O156'];
        sheet.getRangeList(dateCells).getRanges().forEach(range => range.setValue(date));
        refreshBlockLinks_(sheet);
        const schema = schemaV2_(sheet);
        if (schema) {
          schema.sheetId = sheet.getSheetId(); schema.title = name;
          sheet.getRange('GW6').setValue(JSON.stringify(schema));
        }
      }
      if (!registered.has(name)) {
        periods.appendRow([name, new Date(year, offset, 1), sheet.getSheetId()]);
        registered.add(name);
      }
    });
    if (hasApprovedLayout_(model)) {
      book.getSheets().filter(sheet => MONTH_PATTERN_.test(sheet.getName()) &&
        hasApprovedLayout_(sheet)).forEach(refreshApprovedNavigation_);
    }
    SpreadsheetApp.flush();
    ensureLateralDashboards_(book);
  } finally {
    lock.releaseLock();
  }
}

function refreshApprovedNavigation_(sheet) {
  const month = sheet.getRange('AZ3').getValue();
  if (!(month instanceof Date)) throw new Error('Competência mensal inválida.');
  const book=sheet.getParent(),sid=sheet.getSheetId();
  const requests=monthNavigationRequests_(nativeIndex_(book),sid,month.getFullYear(),book.getId());
  sheetsCall_(book,':batchUpdate','',{requests});
}

/** Native rich links fit in one compact row; generators refresh the copied year. */
function monthNavigationRequests_(sheets,sid,year,bookId){return compactNavigation_(sheets.find(s=>s.properties.sheetId===sid)||{properties:{sheetId:sid,title:'Jan '+String(year).slice(-2)}},sheets,bookId);}
function compactNavigation_(sheet,sheets,bookId){
 const months=['Jan','Fev','Mar','Abr','Mai','Jun','Jul','Ago','Set','Out','Nov','Dez'],match=sheet.properties.title.match(/^(\w+) (\d{2})$/),year=match?.[2]||'27',month=months.indexOf(match?.[1]||'Jan');
 const years=[...new Set(sheets.filter(s=>/^Jan \d{2}$/.test(s.properties.title)).map(s=>s.properties.title.slice(-2)))].sort();
 const other=offset=>{const n=(2000+Number(year))*12+month+offset;return sheets.find(s=>s.properties.title===months[(n%12+12)%12]+' '+String(Math.floor(n/12)).slice(-2));};
 const rich=labels=>{let text='',runs=[];for(const[label,s]of labels){if(text)text+='  |  ';const at=text.length;text+=label;if(s)runs.push({startIndex:at,format:{link:{uri:'https://docs.google.com/spreadsheets/d/'+bookId+'/edit#gid='+s.properties.sheetId+'&range='+(s.properties.title==='DASHBOARD'?'B2':'DQ1')}}});runs.push({startIndex:text.length,format:{}});}return {userEnteredValue:{stringValue:text},textFormatRuns:runs.filter(r=>r.startIndex<text.length)};};
 return [[0,120,rich(months.map(m=>[m,sheets.find(s=>s.properties.title===m+' '+year)]))],[1,120,rich([['Dashboard',sheets.find(s=>s.properties.title==='DASHBOARD')],['Anterior',other(-1)],['Próximo mês',other(1)]])],[1,121,rich(years.map(y=>['20'+y,sheets.find(s=>s.properties.title==='Jan '+y)]))]].map(([row,column,cell])=>({updateCells:{start:{sheetId:sheet.properties.sheetId,rowIndex:row,columnIndex:column},rows:[{values:[cell]}],fields:'userEnteredValue,textFormatRuns,userEnteredFormat.textFormat.link'}}));
}

/** Atualiza os atalhos depois de inserir linhas ou duplicar o modelo. */
function refreshBlockLinks_(sheet) {
  if (hasApprovedLayout_(sheet)) return refreshApprovedNavigation_(sheet);
  const blocks = entryBlocks_(sheet);
  const launch = (cell, kind, col, label) => {
    const block = blocks.find(item => item.kind === kind);
    if (block) sheet.getRange(cell).setFormula('=HYPERLINK("#gid=' + sheet.getSheetId() +
      '&range=' + col + block.start + '";"' + label + '")');
  };
  launch('AA4', 'pix', 'AZ', 'Pix ›');
  launch('AZ4', 'cartão', 'B', 'Cartão ›');
  if (sheet.getRange('B23').getValue() === 'Saldo atual') {
    launch('AA5', 'receita', 'B', 'Receitas ↓');
    launch('AB5', 'fixas', 'B', 'Fixas ↓');
    launch('BA5', 'fixas', 'AA', 'Compras parceladas ↓');
  }
}

/** Executar uma vez no editor, após revisar as permissões do projeto. */
function installAutomation() {
  // Keep exactly one trigger for every managed handler, preserving unrelated triggers.
  const managed = new Set(['ensureNextYear', 'maintainCapacity', 'handleInstalledEdit', 'handleInstalledChange']);
  const seen = new Set();
  ScriptApp.getProjectTriggers().forEach(t => {
    const handler = t.getHandlerFunction();
    if (!managed.has(handler)) return;
    if (seen.has(handler)) ScriptApp.deleteTrigger(t); else seen.add(handler);
  });
  const existing = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'ensureNextYear');
  if (!existing) ScriptApp.newTrigger('ensureNextYear').timeBased().onMonthDay(1).atHour(5).create();
  const hasCapacity = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'maintainCapacity');
  if (!hasCapacity) ScriptApp.newTrigger('maintainCapacity').timeBased().everyDays(1).atHour(4).create();
  const hasEdit = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'handleInstalledEdit');
  if (!hasEdit) ScriptApp.newTrigger('handleInstalledEdit')
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet()).onEdit().create();
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'handleInstalledChange')) {
    ScriptApp.newTrigger('handleInstalledChange').forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet()).onChange().create();
  }
  PropertiesService.getDocumentProperties().setProperty('ACCOUNTS_INSTALLED_EDIT', 'ready');
  const handlers = ScriptApp.getProjectTriggers()
    .filter(t => t.getEventType() === ScriptApp.EventType.CLOCK)
    .map(t => t.getHandlerFunction());
  console.log('Gatilhos de horário: ' + handlers.join(', '));
  const status = automationStatus();
  const control = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('_CONTROLE_EXECUCAO');
  if (control) control.appendRow([new Date(), SpreadsheetApp.getActiveSpreadsheet().getId(),
    'Apps Script V2 — acionadores verificados', 'Projeto vinculado', 'Sim',
    JSON.stringify(status), 'Acionadores únicos por função', '', '', '']);
  return status;
}

function automationStatus() {
  const result = {version: AUTOMATION_REVISION_, lastEvent:PropertiesService.getDocumentProperties().getProperty('ACCOUNTS_LAST_EVENT'), triggers: ScriptApp.getProjectTriggers()
    .map(t => ({handler: t.getHandlerFunction(), event: String(t.getEventType())}))};
  console.log(JSON.stringify(result)); return result;
}

function handleInstalledChange(e) {
  // ON_EDIT owns edits; ON_CHANGE must not execute the same work a second time.
  if(!e || !['OTHER','INSERT_ROW','REMOVE_ROW','INSERT_COLUMN','REMOVE_COLUMN','INSERT_GRID','REMOVE_GRID'].includes(e.changeType))return;
  const book=e.source || SpreadsheetApp.getActiveSpreadsheet();
  const lock=LockService.getDocumentLock();if(!lock.tryLock(1000))return;
  try {
    const state=workState_();state.scanRequested=true;saveWork_(state);
    const sheet=book.getActiveSheet();
    if(MONTH_PATTERN_.test(sheet.getName())) {
      const job=queueMonth_(state,sheet.getSheetId(),{capacity:true,lateral:true});saveWork_(state);
      runMonthQueue_(book,state,{ids:[job.id],deadline:Date.now()+45000,maxWrites:2});
      ensureLateralDashboards_(book,sheet);
    }
  } finally {lock.releaseLock();}
}

/** Existing daily CLOCK: scans are batched; only changed months receive work. */
function maintainCapacity() {
  const lock=LockService.getDocumentLock();if(!lock.tryLock(1000))return {pending:true,reason:'busy'};
  try {
    const book=SpreadsheetApp.getActiveSpreadsheet(),state=workState_();
    const deadline=Date.now()+90000;
    enqueueChartTheme_(book,state);
    scanMaintenance_(book,state);
    let writes=0;
    while(state.queue.length&&Date.now()<deadline-12000&&writes<50){
      const before=JSON.stringify(state.queue);
      const completed=runMonthQueue_(book,state,{deadline,maxWrites:50-writes});writes+=completed;
      if(!completed&&JSON.stringify(state.queue)===before)break;
    }
    if(state.verifyRequested&&!state.queue.length&&Date.now()<deadline-15000)return finishLateralVerification_(book,state);
    return reportWork_(book,state);
  } finally {lock.releaseLock();}
}

/** One installation action; the existing CLOCK resumes any unfinished queue. */
function startOptimizedMaintenance(){
  const lock=LockService.getDocumentLock();if(!lock.tryLock(1000))return {ready:false,pending:true,reason:'busy'};
  try{const state=workState_(),book=SpreadsheetApp.getActiveSpreadsheet();state.scanRequested=true;state.verifyRequested=true;for(const x of monthlyNative_(book))queueMonth_(state,x.properties.sheetId,{donut:true});const dashboard=book.getSheetByName('DASHBOARD');if(dashboard)queueMonth_(state,dashboard.getSheetId(),{donut:true});saveWork_(state);}finally{lock.releaseLock();}
  return maintainCapacity();
}

/** Insere dentro da tabela nativa para que faixa, estilo e dropdown avancem juntos. */
function maintainSheetCapacity_(sheet, editedRange) {
  if(hasApprovedLayout_(sheet))return maintainNativeCapacity_(sheet.getParent(),sheet.getSheetId());
  const reserve=5,addRows=50;
  const markers = () => {
    const labels = sheet.getRange(1, 2, sheet.getLastRow(), 1).getDisplayValues()
      .map(row => row[0]);
    const indices = [];
    labels.forEach((label, i) => { if (label === 'FIM CONTROLE') indices.push(i + 1); });
    const locate = title => labels.indexOf(title) + 1;
    const result = {indices, rec: locate('RECEITAS DO MÊS'),
      fix: locate('DESPESAS FIXAS'), card: locate('GASTOS CARTÃO')};
    if (indices.length !== 3 || !result.rec || !result.fix || !result.card ||
        sheet.getRange(26, 52).getDisplayValue() !== 'GASTOS PIX') {
      throw new Error('Layout mensal inválido: ' + sheet.getName());
    }
    return result;
  };
  const freeAtEnd = (column, first, last) => {
    if (last < first) return 0;
    const values = sheet.getRange(first, column, last - first + 1, 1).getValues();
    let free = 0;
    for (let i = values.length - 1; i >= 0 && String(values[i][0]).trim() === ''; i--) free++;
    return free;
  };
  let state = markers();
  let inserted = false;
  if (Math.min(freeAtEnd(3, state.rec + 4, state.indices[0] - 1),
               freeAtEnd(53, 30, state.indices[0])) <= reserve) {
    sheet.insertRowsBefore(state.indices[0] - 1, addRows);
    state = markers();
    inserted = true;
  }
  if (freeAtEnd(3, state.fix + 4, state.indices[1] - 1) <= reserve) {
    sheet.insertRowsBefore(state.indices[1] - 1, addRows);
    state = markers();
    inserted = true;
  }
  if (freeAtEnd(3, state.card + 4, state.indices[2] - 1) <= reserve) {
    sheet.insertRowsBefore(state.indices[2] - 1, addRows);
    inserted = true;
  }
  if (inserted) refreshBlockLinks_(sheet);
}

/** December-only growth for dynamic spills. Called after edits and daily capacity maintenance. */
function ensureDez26DynamicCapacity_(book) {
  const state=workState_();
  for(const x of readMonthHeads_(book)){try{lateralCounts_(x.head);}catch(_){queueMonth_(state,x.sheet.properties.sheetId,{source:true,lateral:true});}}
  saveWork_(state);
}

function ensureDynamicMonthCapacity_(sheet) {
  if (!sheet || sheet.getMaxColumns() < 225) return;
  const markers = sheet.getRange(1, 205, sheet.getLastRow(), 1).getValues();
  const index = markers.findIndex(row => ['DYNAMIC_DETAILS_DEC26_V1','DYNAMIC_DETAILS_V2'].includes(row[0]));
  if (index < 1) return;
  const markerRow = index + 1;
  const start = markerRow + 3;
  const needed = sheet.getRange(markerRow - 1, 205).getValue();
  if (typeof needed !== 'number' || !Number.isFinite(needed)) throw new Error('Contagem dinâmica de capacidade indisponível.');
  const previous = sheet.getMaxRows();
  if (needed <= previous) return;
  const target = Math.ceil(needed / 50) * 50;
  assertCellBudget_(sheet.getParent(), (target - previous) * sheet.getMaxColumns());
  sheet.insertRowsAfter(previous, target - previous);
  const added = target - previous;
  sheet.setRowHeights(previous + 1, added, 40);
  sheet.getRange(previous + 1, 173, added, 7).mergeAcross();
  sheet.getRange(previous + 1, 183, added, 2).mergeAcross();
  sheet.getRange(previous + 1, 121, added, 64).setFontFamily('Arial').setFontSize(10).setWrap(true).setVerticalAlignment('middle').setBackground('#FFFDFC');
  sheet.getRange(previous + 1, 122, added, 1).setNumberFormat('"R$" #,##0.00');
  sheet.getRange(previous + 1, 123, added, 1).setNumberFormat('0.0%');
  sheet.getRange(previous + 1, 181, added, 1).setNumberFormat('mmm/yy');
  sheet.getRange(previous + 1, 182, added, 1).setNumberFormat('"R$" #,##0.00');
  let collapsed = false;
  try { const group = sheet.getRowGroup(start, 1); collapsed = group.isCollapsed(); group.remove(); } catch (_) {}
  sheet.getRange(start, 1, target - start + 1, 1).shiftRowGroupDepth(1);
  if (collapsed) sheet.getRowGroup(start, 1).collapse();
}

function assertCellBudget_(book, added) {
  const used = book.getSheets().reduce((sum,s) => sum + s.getMaxRows()*s.getMaxColumns(), 0);
  if (used + added > 20000000) throw new Error('Accounts: limite nativo de células atingido; dados preservados.');
}

function autoCategoryFormula_(row, block) {
  const letter = n => {let s=''; for(;n;n=Math.floor((n-1)/26))s=String.fromCharCode(65+(n-1)%26)+s;return s;};
  const desc = letter(block.description) + row;
  if (block.kind === 'receita') return '=IF(OR(' + desc + '<>"";' + letter(block.amount) + row + '<>"");"Receita";"")';
  const normalized = 'LOWER(TRIM(REGEXREPLACE(REGEXREPLACE(TO_TEXT(' + desc + ');"[0-9]+/[0-9]+";"");"[^A-Za-zÀ-ÿ ]";" ")))';
  const keys="'_ACCOUNTS_CONFIG'!D$2:D",cats="'_ACCOUNTS_CONFIG'!E$2:E";
  const keywords='IFNA(INDEX(\'_ACCOUNTS_CONFIG\'!H$2:H;MATCH(TRUE;(REGEXMATCH(n;\'_ACCOUNTS_CONFIG\'!G$2:G)*(\'_ACCOUNTS_CONFIG\'!G$2:G<>""))>0;0));"Revisar")';
  return '=IF('+desc+'="";"";LET(n;'+normalized+';IFNA(XLOOKUP("desc|"&n;'+keys+';'+cats+');IFNA(XLOOKUP("merchant|"&IFERROR(REGEXEXTRACT(n;"^[a-zà-ÿ]+");"");'+keys+';'+cats+');'+keywords+'))))';
}

function maintainV2Categories_(sheet, range, blocks) {
  const book=sheet.getParent(),allowed=new Set(Object.keys(ACCOUNTS_TAXONOMY_)),requests=[],learned=new Map();
  for(const block of blocks){
    const first=Math.max(block.first,range.getRow()),last=Math.min(block.end,range.getLastRow());
    if(first>last||range.getColumn()>block.rightmost||range.getLastColumn()<block.column)continue;
    const band=sheet.getRange(first,block.column,last-first+1,block.rightmost-block.column+1);
    const values=band.getValues(),formulas=band.getFormulas();
    const explicit=range.getColumn()<=block.category&&range.getLastColumn()>=block.category;
    values.forEach((v,i)=>{
      const row=first+i,category=v[block.category-block.column],desc=v[block.description-block.column];
      if(block.kind==='cartão'&&!v[122-block.column]&&!formulas[i][122-block.column])requests.push(cellRequest_(sheet.getSheetId(),row,122,'=IF(DQ'+row+'="";"";IFERROR(REGEXEXTRACT(TO_TEXT(DQ'+row+');"(?:^|[^0-9A-Za-z/])([0-9]{1,3}/[0-9]{1,3})(?:$|[^0-9A-Za-z/])");"—"))'));
      if(explicit&&category&&!formulas[i][block.category-block.column]&&allowed.has(category)&&desc){
        const n=String(desc).replace(/[0-9]+\/[0-9]+/g,'').replace(/[^A-Za-zÀ-ÿ ]/g,' ').trim().replace(/\s+/g,' ').toLowerCase();
        learned.set('desc|'+n,category);
      }else if(!category&&!formulas[i][block.category-block.column])requests.push(cellRequest_(sheet.getSheetId(),row,block.category,autoCategoryFormula_(row,block)));
    });
  }
  if(learned.size){
    const cfg=nativeIndex_(book).find(s=>s.properties.title==='_ACCOUNTS_CONFIG');
    if(!cfg)throw Error('Configuração de categorias ausente.');
    const rows=batchValues_(book,["'_ACCOUNTS_CONFIG'!D2:E"+cfg.properties.gridProperties.rowCount])[0],keys=new Map(),free=[];
    rows.forEach((r,i)=>{if(r[0])keys.set(r[0],i+2);else free.push(i+2);});
    let next=rows.length+2,needed=cfg.properties.gridProperties.rowCount;
    for(const [key,category] of learned){let row=keys.get(key);if(row){if(rows[row-2]?.[1]!==category)requests.push(cellRequest_(cfg.properties.sheetId,row,5,category));}
      else{row=free.length?free.shift():next++;needed=Math.max(needed,row);requests.push({updateCells:{start:{sheetId:cfg.properties.sheetId,rowIndex:row-1,columnIndex:3},rows:[{values:[{userEnteredValue:{stringValue:key}},{userEnteredValue:{stringValue:category}}]}],fields:'userEnteredValue'}});keys.set(key,row);}}
    if(needed>cfg.properties.gridProperties.rowCount){const add=Math.ceil((needed-cfg.properties.gridProperties.rowCount)/100)*100;assertCellBudget_(book,add*cfg.properties.gridProperties.columnCount);requests.unshift({appendDimension:{sheetId:cfg.properties.sheetId,dimension:'ROWS',length:add}});}
  }
  // One native batch for the entire paste, including learned corrections.
  if(requests.length)sheetsCall_(book,':batchUpdate','',{requests});
}

function extendV2InputRows_(sheet, first, count) {
  for (const block of approvedEntryBlocks_(sheet)) {
    if(first<block.first || first+count-1>block.end)continue;
    const source=sheet.getRange(first-1,block.column,1,block.rightmost-block.column+1);
    const dest=sheet.getRange(first,block.column,count,block.rightmost-block.column+1);
    source.copyTo(dest,SpreadsheetApp.CopyPasteType.PASTE_FORMAT,false);
    // Native copy avoids reconstructing rules without their UI-only dropdown metadata.
    source.copyTo(dest,SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION,false);
    sheet.getRange(first,block.category,count,1).setFormulas(Array.from({length:count},(_,i)=>[autoCategoryFormula_(first+i,block)]));
    if(block.kind==='cartão') {
      // R1C1 formulas adjust to each inserted row without copying literal manual choices.
      for(const col of [122,127,144]) {
        const f=sheet.getRange(first-1,col).getFormulaR1C1();
        if(f)sheet.getRange(first,col,count,1).setFormulaR1C1(f);
      }
    }
  }
}

/** Diagnóstico não altera entradas e não registra valores financeiros. */
function diagnoseAccounts() {
  const book=SpreadsheetApp.getActiveSpreadsheet();
  const result={version:AUTOMATION_REVISION_,spreadsheetId:book.getId(),
    sheets:readMonthHeads_(book).map(x=>({name:x.sheet.properties.title,schema:String(x.head[4]).startsWith('ACCOUNTS_SCHEMA_V2')?2:1,approved:x.head[0]==='accounts-layout-v1'})),
    automation:automationStatus()};
  console.log(JSON.stringify(result));
  return result;
}
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Accounts')
    .addItem('Configuração inicial','configuracaoInicial')
    .addSeparator()
    .addItem('Diagnóstico','showAccountsDiagnostic')
    .addItem('Atualizar e conferir capacidade','maintainCapacity')
    .addItem('Instalar / conferir automação','installAutomation').addToUi();
}

/** Menu entry: creates the managed triggers once per copy, without duplicates. */
function configuracaoInicial() {
  const ui = SpreadsheetApp.getUi();
  const status = installAutomation();
  ui.alert('Accounts', 'Automação configurada. Gatilhos registrados: ' + status.triggers.length + '.', ui.ButtonSet.OK);
}
function showAccountsDiagnostic() {
  const result=diagnoseAccounts();
  SpreadsheetApp.getUi().alert('Accounts',JSON.stringify(result,null,2),SpreadsheetApp.getUi().ButtonSet.OK);
}
/** Texto original permanece intacto, inclusive quando inválido. */
function installmentState_(value) {
  const text=String(value || '').trim();
  if (!text || text==='—') return {valid:true,current:1,total:1,future:false};
  const m=text.match(/^(\d+)\/(\d+)$/);
  if(!m)return {valid:false};
  const current=Number(m[1]),total=Number(m[2]);
  return {valid:current>=1 && total>=current,current,total,future:current>=1 && total>current};
}
function validateEditedInstallments_(sheet,range,blocks) {
  const block=blocks.find(b=>b.kind==='cartão');
  if(!block || range.getColumn()>block.rightmost || range.getLastColumn()<block.column)return;
  const first=Math.max(block.first,range.getRow()),last=Math.min(block.end,range.getLastRow());
  if(first>last)return;
  const schema=schemaV2_(sheet);
  const col=schema.installmentColumn || schema.descriptionColumn+1;
  const cells=sheet.getRange(first,col,last-first+1,1);
  const values=cells.getDisplayValues(),notes=cells.getNotes();
  const warning='Accounts: parcela inválida. Use atual/total, com 1 <= atual <= total.';
  let changed=false;
  values.forEach((r,i)=>{
    const state=installmentState_(r[0]);
    if(!state.valid && !notes[i][0]){notes[i][0]=warning;changed=true;}
    if(state.valid && notes[i][0]===warning){notes[i][0]='';changed=true;}
  });
  if(changed)cells.setNotes(notes);
}

/** Evento sem descrição nem valores; permite conferir a execução real em nuvem. */
function recordAutomationEvent_(kind,sheet,status) {
  const entry={time:new Date().toISOString(),kind,sheet:sheet.getName(),status};
  PropertiesService.getDocumentProperties().setProperty('ACCOUNTS_LAST_EVENT',JSON.stringify(entry));
  const audit=sheet.getParent().getSheetByName('_CONTROLE_EXECUCAO');
  if(audit)audit.appendRow([new Date(),'Apps Script V3',kind,sheet.getName(),status]);
}
/** Executar em cópia para comprovar a escrita do projeto e a permissão de manutenção. */
function verifyAccountsCloud() {
  const result=diagnoseAccounts();
  result.migrated=result.sheets.filter(s=>MONTH_PATTERN_.test(s.name)&&s.schema===2).length;
  result.taxonomy=Object.keys(ACCOUNTS_TAXONOMY_).length;
  result.activeSpreadsheet=result.spreadsheetId;
  console.log(JSON.stringify(result));return result;
}

/** Match export endpoints to actual current input bands after a native insertion. */
function refreshExportRanges_(sheet) {
  const target=sheet.getRange('CA2'),before=target.getFormula();if(!before)return;
  const after=exportForBlocks_(before,approvedEntryBlocks_(sheet));if(after!==before)target.setFormula(after);
}

/** Lateral V3: existing sources remain in HB:KG; new presentation starts at KO. */
const LATERAL_REVISION_ = 'accounts-lateral-v3-20261202';
function lateralCountsFormula_() {
  return '=IFNA(ROWS(FILTER(HB2:HB;HB2:HB<>"";HC2:HC>0;HC2:HC<HD2:HD;HF2:HF>0));0)&"|"&(COUNTIFS(PARCELAMENTOS!D9:D;">"&$CZ$1;PARCELAMENTOS!M9:M;"Registrada";PARCELAMENTOS!J9:J;">0")+COUNTIFS(PARCELAMENTOS!D9:D;">"&$CZ$1;PARCELAMENTOS!M9:M;"Projetada";PARCELAMENTOS!J9:J;">0"))';
}

/** Pure builder: every column allocation derives from the live counts, never a card cap. */
function buildLateralRequests_(sheet, counts, previous) {
  const sid=sheet.properties.sheetId, rows=sheet.properties.gridProperties.rowCount;
  const n=Number(counts[0]), future=Number(counts[1]);
  if(!Number.isInteger(n)||n<0||!Number.isInteger(future)||future<0)throw Error('Contagem lateral inválida.');
  const bands=Math.max(1,Math.ceil(n/3)), detailBands=Math.max(1,Math.ceil(future/10));
  const end=Math.max(306+3*bands,300+3*detailBands), oldEnd=previous ? previous.end : 300;
  if(end>18278)throw Error('Limite nativo de colunas atingido; nenhuma compra foi omitida.');
  const pix=sheet.tables.find(t=>t.name.startsWith('tPix')&&t.range.startColumnIndex===120);
  if(!pix)throw Error('Tabela Pix atual ausente.');
  const shift=pix.range.startRowIndex-68;
  const pos=r=>r>=66&&r<=79?r+shift:r;
  const out=[], rgb=h=>({red:parseInt(h.slice(0,2),16)/255,green:parseInt(h.slice(2,4),16)/255,blue:parseInt(h.slice(4,6),16)/255});
  const rg=(a,b,c,d)=>({sheetId:sid,startRowIndex:pos(a),endRowIndex:pos(b),startColumnIndex:c,endColumnIndex:d});
  const put=(r,c,v)=>out.push({updateCells:{start:{sheetId:sid,rowIndex:pos(r-1),columnIndex:c},rows:[{values:[{userEnteredValue:{[typeof v==='number'?'numberValue':v.startsWith('=')?'formulaValue':'stringValue']:v}}]}],fields:'userEnteredValue'}});
  const fmt=(a,b,c,d,f)=>out.push({repeatCell:{range:rg(a,b,c,d),cell:{userEnteredFormat:f},fields:Object.keys(f).map(k=>'userEnteredFormat.'+k).join(',')}});
  const dim=(axis,a,b,p)=>out.push({updateDimensionProperties:{range:{sheetId:sid,dimension:axis,startIndex:axis==='ROWS'?pos(a):a,endIndex:axis==='ROWS'?pos(b):b},properties:p,fields:Object.keys(p).join(',')}});
  const merge=(a,b,c,d)=>out.push({mergeCells:{range:rg(a,b,c,d),mergeType:'MERGE_ALL'}});
  const wine=rgb('681633'),pink=rgb('FBE7EC'),paper=rgb('FFFDFC'),muted=rgb('73666B');
  const base={backgroundColorStyle:{rgbColor:paper},textFormat:{fontFamily:'Arial',fontSize:14,foregroundColorStyle:{rgbColor:wine}},verticalAlignment:'MIDDLE',wrapStrategy:'WRAP'};
  if(end>sheet.properties.gridProperties.columnCount)out.push({appendDimension:{sheetId:sid,dimension:'COLUMNS',length:end-sheet.properties.gridProperties.columnCount}});
  const clearEnd=Math.max(end,oldEnd);
  // Only owned presentation cells; no technical source, input table or learned rule is cleared.
  for(const [a,b] of [[0,19],[66,79]])out.push({repeatCell:{range:rg(a,b,300,clearEnd),cell:{},fields:'userEnteredValue,userEnteredFormat'}});
  for(const [a,b] of [[0,19],[66,79]])out.push({unmergeCells:{range:rg(a,b,300,clearEnd)}});
  fmt(0,19,300,end,base);fmt(66,79,300,end,base);
  for(let c=300;c<end;c+=3){dim('COLUMNS',c,c+1,{pixelSize:720,hiddenByUser:false});dim('COLUMNS',c+1,c+2,{pixelSize:180,hiddenByUser:false});dim('COLUMNS',c+2,c+3,{pixelSize:28,hiddenByUser:false});}
  // Technical columns stay hidden, including the seven unused columns before the new area.
  dim('COLUMNS',205,298,{hiddenByUser:true});
  if(clearEnd>end)dim('COLUMNS',end,clearEnd,{hiddenByUser:true});
  dim('ROWS',8,19,{hiddenByUser:false});
  for(const r of [8,12,16])dim('ROWS',r,r+1,{pixelSize:88});
  for(const r of [9,13,17])dim('ROWS',r,r+1,{pixelSize:44});
  for(const r of [10,14,18])dim('ROWS',r,r+1,{pixelSize:74});
  for(const r of [11,15])dim('ROWS',r,r+1,{pixelSize:26});
  dim('ROWS',69,79,{pixelSize:76});
  merge(0,2,300,305);put(1,300,'HORIZONTE FINANCEIRO');fmt(0,2,300,305,{backgroundColorStyle:{rgbColor:wine},textFormat:{fontSize:22,bold:true,foregroundColorStyle:{rgbColor:rgb('FFFFFF')}}});
  merge(6,7,300,305);put(7,300,'PROJEÇÃO DOS PRÓXIMOS MESES');
  merge(2,4,300,305);put(3,300,'="Compromissos futuros · "&TEXT(SUM(IM2:IM);"R$ #,##0.00")&" · Minha parte "&TEXT(SUM(IP2:IP);"R$ #,##0.00")');
  const futureChart=(sheet.charts||[]).find(c=>c.spec.basicChart?.chartType==='COLUMN');
  if(!futureChart)throw Error('Gráfico de colunas existente não encontrado.');
  const spec=JSON.parse(JSON.stringify(futureChart.spec));
  spec.title='Compromissos futuros por competência';spec.fontName='Arial';spec.hiddenDimensionStrategy='SHOW_ALL';spec.titleTextFormat={fontSize:18,bold:true,foregroundColorStyle:{rgbColor:wine}};
  spec.backgroundColorStyle={rgbColor:paper};delete spec.backgroundColor;
  spec.basicChart.axis=[{position:'BOTTOM_AXIS',title:'Competências com compromissos',format:{fontFamily:'Arial',fontSize:14}},{position:'LEFT_AXIS',title:'R$',format:{fontFamily:'Arial',fontSize:13}}];
  spec.basicChart.legendPosition='NO_LEGEND';spec.basicChart.headerCount=0;
  spec.basicChart.domains=[{domain:{sourceRange:{sources:[rg(1,rows,248,249)]}}}];
  spec.basicChart.series=[{series:{sourceRange:{sources:[rg(1,rows,246,247)]}},targetAxis:'LEFT_AXIS',colorStyle:{rgbColor:wine},dataLabel:{type:'DATA',placement:'OUTSIDE_END',textFormat:{fontSize:14}}}];
  out.push({updateChartSpec:{chartId:futureChart.chartId,spec}},{updateEmbeddedObjectPosition:{objectId:futureChart.chartId,newPosition:{overlayPosition:{anchorCell:{sheetId:sid,rowIndex:8,columnIndex:300},widthPixels:1828,heightPixels:710}},fields:'*'}});
  merge(0,2,306,end-1);put(1,306,'COMPRAS PARCELADAS');fmt(0,2,306,end-1,{backgroundColorStyle:{rgbColor:wine},textFormat:{fontSize:22,bold:true,foregroundColorStyle:{rgbColor:rgb('FFFFFF')}}});
  put(3,306,'=IFERROR(VALUE(INDEX(SPLIT($GW$8;"|");1;1));0)&" compras iniciadas com parcelas futuras"');
  const data='FILTER($HB$2:$HO;$HB$2:$HB<>"";$HC$2:$HC>0;$HC$2:$HC<$HD$2:$HD;$HF$2:$HF>0)';
  // Eleven rows = three spacious cards and two separators. Further cards spill horizontally.
  put(9,306,'=IFNA(LET(d;'+data+';MAKEARRAY(11;ROUNDUP(ROWS(d)/3;0)*3;LAMBDA(r;c;LET(i;QUOTIENT(c-1;3)*3+QUOTIENT(r-1;4)+1;line;MOD(r-1;4);part;MOD(c-1;3);IF(OR(i>ROWS(d);line=3;part=2);"";LET(p;INDEX(d;i;10);SWITCH(line;0;IF(part=0;TRIM(REGEXREPLACE(INDEX(d;i;1);"(?:^|[^0-9])[0-9]{1,3}/[0-9]{1,3}(?:$|[^0-9])";" "))&" "&INDEX(d;i;2)&"/"&INDEX(d;i;3)&" — "&TEXT(INDEX(d;i;4);"R$ #,##0.00");"");1;IF(part=1;TEXT(p;"0%");SPARKLINE(HSTACK(p;1-p);VSTACK(HSTACK("charttype";"bar");HSTACK("max";1);HSTACK("color1";"#681633");HSTACK("color2";"#E9A4B2"))));2;IF(part=0;INDEX(d;i;5)&" parcelas restantes · Saldo futuro "&TEXT(INDEX(d;i;6);"R$ #,##0.00");""))))))));"Sem compras iniciadas com parcelas futuras")');
  for(let c=306;c<306+3*bands;c+=3)for(const r of [8,12,16]){
    fmt(r,r+3,c,c+2,{backgroundColorStyle:{rgbColor:pink},padding:{left:12,right:12,top:6,bottom:6}});
    fmt(r,r+1,c,c+1,{textFormat:{fontFamily:'Arial',fontSize:17,bold:true,foregroundColorStyle:{rgbColor:wine}}});
    fmt(r+1,r+2,c+1,c+2,{horizontalAlignment:'CENTER',textFormat:{fontSize:24,bold:true,foregroundColorStyle:{rgbColor:wine}}});
    fmt(r+2,r+3,c,c+1,{textFormat:{fontSize:13,foregroundColorStyle:{rgbColor:muted}}});
    out.push({updateBorders:{range:rg(r,r+3,c,c+2),top:{style:'NONE'},bottom:{style:'NONE'}}});
  }
  // Per-purchase details, ten rows per horizontal band: no hidden reserve rows or giant TEXTJOIN.
  const schedule='SORT(FILTER(HSTACK(PARCELAMENTOS!D9:D;PARCELAMENTOS!E9:E;PARCELAMENTOS!H9:H&"/"&PARCELAMENTOS!I9:I;PARCELAMENTOS!J9:J;PARCELAMENTOS!L9:L);PARCELAMENTOS!D9:D>$CZ$1;REGEXMATCH(PARCELAMENTOS!M9:M;"^(Registrada|Projetada)$");PARCELAMENTOS!J9:J>0);1;TRUE;2;TRUE)';
  merge(66,67,300,305);put(67,300,'O QUE COMPÕE CADA COMPETÊNCIA');
  put(70,300,'=IFNA(LET(d;'+schedule+';MAKEARRAY(10;ROUNDUP(ROWS(d)/10;0)*3;LAMBDA(r;c;LET(i;QUOTIENT(c-1;3)*10+r;part;MOD(c-1;3);IF(OR(i>ROWS(d);part=2);"";IF(part=1;INDEX(d;i;4);TEXT(INDEX(d;i;1);"mmm/yy")&" · "&INDEX(d;i;2)&" "&INDEX(d;i;3)&CHAR(10)&"Minha parte "&TEXT(INDEX(d;i;5);"R$ #,##0.00")))))));"Sem compromissos futuros")');
  for(let c=300;c<300+detailBands*3;c+=3){put(69,c,'Competência · compra · parcela · minha parte');put(69,c+1,'Fatura bruta');fmt(68,69,c,c+2,{backgroundColorStyle:{rgbColor:pink},textFormat:{fontSize:14,bold:true,foregroundColorStyle:{rgbColor:wine}}});fmt(69,79,c+1,c+2,{numberFormat:{type:'CURRENCY',pattern:'"R$" #,##0.00'},horizontalAlignment:'RIGHT'});}
  // Fix the existing income gauge without touching its source ratio or proportional bar.
  out.push({unmergeCells:{range:rg(8,19,172,179)}});
  merge(9,12,172,179);merge(15,19,172,179);merge(13,14,172,179);
  put(10,172,'=IF(ISNUMBER($FR$2);$FR$2;"—")');
  fmt(9,12,172,179,{numberFormat:{type:'PERCENT',pattern:'0%'},textFormat:{fontSize:40,bold:true,foregroundColorStyle:{rgbColor:wine}},horizontalAlignment:'CENTER',verticalAlignment:'MIDDLE',wrapStrategy:'WRAP',padding:{top:8,bottom:8,left:8,right:8}});
  fmt(15,19,172,179,{textFormat:{fontSize:11,foregroundColorStyle:{rgbColor:muted}},horizontalAlignment:'CENTER',verticalAlignment:'MIDDLE',wrapStrategy:'WRAP',padding:{top:8,bottom:8,left:10,right:10}});
  if(!sheet.tables.some(t=>t.name.startsWith('tFixas')&&t.range.startColumnIndex===180)){
  // Replace the obsolete lower links with useful financial states near the main panel.
  out.push({unmergeCells:{range:rg(66,79,172,205)}});
  out.push({repeatCell:{range:rg(66,79,172,184),cell:{},fields:'userEnteredValue'}});
  fmt(66,79,172,184,base);merge(66,67,172,179);put(67,172,'DETALHES DO MÊS');merge(66,67,180,184);put(67,180,'LEITURA DOS INDICADORES');
  const states=[['Minha parte no cartão','HR3'],['Reembolsos pendentes','HR6'],['Reembolsos recebidos','HR5'],['Devido ao banco','HR12'],['Pressão no caixa','HR13'],['Despesas pagas','SUMIFS(CP2:CP;CJ2:CJ;"Pago")'],['Despesas pendentes','SUMIFS(CP2:CP;CJ2:CJ;"Pendente")+SUMIFS(CP2:CP;CJ2:CJ;"Vencido")'],['Futuro · minha parte','HR10'],['Futuro · terceiros','HR11']];
  states.forEach(([label,f],i)=>{const r=70+i;merge(r-1,r,172,176);merge(r-1,r,176,179);put(r,172,label);put(r,176,'='+f);fmt(r-1,r,176,179,{numberFormat:{type:'CURRENCY',pattern:'"R$" #,##0.00'},horizontalAlignment:'RIGHT',textFormat:{fontSize:12,bold:true,foregroundColorStyle:{rgbColor:wine}}});});
  merge(69,73,180,184);put(70,180,'Fatura bruta = meu valor + valor de terceiros. Reembolso recebido reduz a pressão no caixa; não quita a fatura.');
  merge(74,79,180,184);put(75,180,'O progresso acompanha a competência da compra. Previsto, registrado e pago continuam separados. O histórico inferior está preservado nos grupos recolhidos.');
  }
  // Keep every legacy formula and historical cell, collapsing only the region after the input.
  if(!previous){
    const card=sheet.tables.find(t=>t.name.startsWith('tCartao')&&t.range.startColumnIndex===120);
    if(!card||card.range.endRowIndex>=349)throw Error('Limite inferior da fatura exige revisão.');
    out.push({addDimensionGroup:{range:{sheetId:sid,dimension:'ROWS',startIndex:card.range.endRowIndex,endIndex:349}}});
    // Sheets joins adjacent depth-one groups into one parent ending at the current grid edge.
    const adjacent=(sheet.rowGroups||[]).filter(g=>g.depth===1&&g.range.endIndex===card.range.endRowIndex);
    const parentStart=adjacent.length?Math.min(...adjacent.map(g=>g.range.startIndex)):card.range.endRowIndex;
    out.push({updateDimensionGroup:{dimensionGroup:{range:{sheetId:sid,dimension:'ROWS',startIndex:parentStart,endIndex:rows},depth:1,collapsed:true},fields:'collapsed'}});
    dim('ROWS',card.range.endRowIndex,rows,{hiddenByUser:true});
  }
  const config={revision:LATERAL_REVISION_,end,bands,detailBands,rows,sheetId:sid,title:sheet.properties.title};
  put(3,204,JSON.stringify(config));put(8,204,lateralCountsFormula_());put(4,204,LATERAL_REVISION_);
  // Reject accidental writes to current editable tables, including formulas/formatting.
  for(const req of out){const x=req.updateCells||req.repeatCell||req.mergeCells||req.unmergeCells;
    if(!x)continue;const q=x.range||{sheetId:sid,startRowIndex:x.start.rowIndex,endRowIndex:x.start.rowIndex+1,startColumnIndex:x.start.columnIndex,endColumnIndex:x.start.columnIndex+1};
    for(const t of sheet.tables.filter(t=>t.range.startColumnIndex>=120)){const z=t.range;
      if(q.startRowIndex<z.endRowIndex&&q.endRowIndex>z.startRowIndex&&q.startColumnIndex<z.endColumnIndex&&q.endColumnIndex>z.startColumnIndex)throw Error('Apresentação intercepta tabela '+t.name);}
  }
  return out;
}

/** Uses Google's own Sheets endpoint only. Does not install or replace any trigger. */
function ensureLateralDashboards_(book, editedSheet) {
  delete NATIVE_RUN_.heads; // Edits may have changed counters since schema discovery.
  const state=workState_(),heads=readMonthHeads_(book),affected=[];
  for(const item of heads){try{if(lateralChanged_(item.sheet,item.head)){queueMonth_(state,item.sheet.properties.sheetId,{lateral:true});affected.push(item.sheet.properties.sheetId);}}
    catch(_){queueMonth_(state,item.sheet.properties.sheetId,{source:true,lateral:true});affected.push(item.sheet.properties.sheetId);}}
  if(editedSheet)affected.unshift(editedSheet.getSheetId());
  saveWork_(state);
  // No global sweep on edits. Only the edited month and changed counter signatures qualify.
  if(editedSheet)runMonthQueue_(book,state,{ids:[...new Set(affected)],deadline:Date.now()+30000,maxWrites:6});
}

/** One manual request; existing cloud handlers resume it if maintenance is still pending. */
function verifyLateralInstallation() {
  const lock=LockService.getDocumentLock();if(!lock.tryLock(1000))return {ready:false,pending:true,reason:'busy'};
  try {
    const book=SpreadsheetApp.getActiveSpreadsheet(),state=workState_();
    state.verifyRequested=true;state.scanRequested=true;saveWork_(state);
    scanMaintenance_(book,state);
    runMonthQueue_(book,state,{deadline:Date.now()+60000,maxWrites:2});
    if(state.queue.length)return reportWork_(book,state);
    return finishLateralVerification_(book,state);
  } finally {lock.releaseLock();}
}

const AUTOMATION_REVISION_='accounts-v3-ui-20261206';
const WORK_KEY_='ACCOUNTS_WORK_V4';
let NATIVE_RUN_={}; // Execution-local only; never trust a cached grid across executions.
function sheetsCall_(book,path,query,body) {
  const url='https://sheets.googleapis.com/v4/spreadsheets/'+book.getId()+path+(query?'?'+query:'');
  const options={headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()},muteHttpExceptions:true,timeoutSeconds:20};
  if(body){options.method='post';options.contentType='application/json';options.payload=JSON.stringify(body);}
  const response=UrlFetchApp.fetch(url,options);
  if(response.getResponseCode()!==200)throw Error('Accounts API '+response.getResponseCode()+': '+response.getContentText().slice(0,180));
  return JSON.parse(response.getContentText());
}
function nativeIndex_(book) {
  if(NATIVE_RUN_.book!==book.getId())NATIVE_RUN_={book:book.getId()};
  if(!NATIVE_RUN_.index){
    const fields='spreadsheetId,sheets(properties,tables(tableId,name,range))';
    NATIVE_RUN_.index=sheetsCall_(book,'','includeGridData=false&fields='+encodeURIComponent(fields)).sheets;
  }
  return NATIVE_RUN_.index;
}
function nativeSheet_(book,id){const s=nativeIndex_(book).find(s=>s.properties.sheetId===id);if(!s)throw Error('Aba removida: '+id);return s;}
function invalidateNative_(){NATIVE_RUN_={};}
function monthlyNative_(book){return nativeIndex_(book).filter(s=>MONTH_PATTERN_.test(s.properties.title)||s.properties.title==='MODELO MÊS');}
function quotedMonth_(name){return "'"+name.replace(/'/g,"''")+"'";}
function batchValues_(book,ranges,formulas) {
  if(!ranges.length)return [];
  // POST keeps large batches below UrlFetchApp's URL-length limit.
  const response=sheetsCall_(book,'/values:batchGetByDataFilter','',{dataFilters:ranges.map(a1Range=>({a1Range})),majorDimension:'ROWS',valueRenderOption:formulas?'FORMULA':'UNFORMATTED_VALUE'});
  return matchedValues_(ranges,response);
}
function matchedValues_(ranges,response){
  const found=new Map(),box=a=>{const m=a.match(/([A-Z]+)([0-9]+)(?::([A-Z]+)([0-9]+))?$/);if(!m)throw Error('Intervalo não delimitado.');const col=s=>[...s].reduce((n,c)=>26*n+c.charCodeAt(0)-64,0);return {r:Number(m[2]),c:col(m[1]),last:Number(m[4]||m[2]),right:col(m[3]||m[1])};};
  for(const item of response.valueRanges||[]){const v=item.valueRange,actual=box(v.range);
    for(const f of item.dataFilters||[])if(f.a1Range){const wanted=box(f.a1Range),data=v.values||[];found.set(f.a1Range,data.slice(wanted.r-actual.r,wanted.last-actual.r+1).map(row=>row.slice(wanted.c-actual.c,wanted.right-actual.c+1)));}}
  return ranges.map(r=>{if(!found.has(r))throw Error('Leitura em lote incompleta; nenhuma escrita preparada.');return found.get(r);});
}
function readMonthHeads_(book) {
  if(!NATIVE_RUN_.heads){
    const sheets=monthlyNative_(book),values=batchValues_(book,sheets.map(s=>quotedMonth_(s.properties.title)+'!GW1:GW8'));
    NATIVE_RUN_.heads=sheets.map((sheet,i)=>({sheet,head:Array.from({length:8},(_,r)=>values[i][r]?.[0]??'')}));
  }
  return NATIVE_RUN_.heads;
}
function monthHead_(sheet){return readMonthHeads_(sheet.getParent()).find(x=>x.sheet.properties.sheetId===sheet.getSheetId())?.head||[];}
function nativeBlocks_(sheet,schema) {
  const shapes=[['tReceitas','receita',181,182,183,204,185],['tPix','pix',121,123,122,144,124],['tFixas','fixas',147,149,148,170,151],['tCartao','cartão',121,124,123,136,147]];
  return shapes.map(([prefix,kind,column,amount,category,id,date])=>{
    const table=(sheet.tables||[]).find(t=>t.name.startsWith(prefix)&&t.range.startColumnIndex>=120);
    if(!table)throw Error('Tabela mensal ausente: '+kind);
    const r=table.range,offset=r.startColumnIndex+1-column;
    column+=offset;amount+=offset;category+=offset;id+=offset;date+=offset;
    if(kind==='cartão'&&schema){amount=schema.amountColumn;category=schema.categoryColumn;id=schema.idColumn;date=schema.dateColumn;}
    return {table,start:r.startRowIndex-1,first:r.startRowIndex+2,end:r.endRowIndex,column,rightmost:r.endColumnIndex,amount,category,id,date,description:column,origin:kind==='cartão'?128:column+12,kind};
  });
}
function columnLetter_(n){let s='';for(;n;n=Math.floor((n-1)/26))s=String.fromCharCode(65+(n-1)%26)+s;return s;}
function exportForBlocks_(formula,blocks) {
  for(const b of blocks){
    const start=columnLetter_(b.column),end=columnLetter_(b.rightmost),target=start+b.first+':'+end+b.end;
    if(b.kind==='receita')formula=formula.replace(/(CHOOSECOLS\()[A-Z]+[0-9]+:[A-Z]+[0-9]+(;5;1;2;3;6)/g,'$1'+target+'$2');
    else if(b.kind==='fixas')formula=formula.replace(/(CHOOSECOLS\()[A-Z]+[0-9]+:[A-Z]+[0-9]+(;5;1;3;4;2)/g,'$1'+target+'$2');
    else{const pair=b.kind==='pix'?['DQ','EO']:['DQ','GB'];formula=formula.replace(new RegExp(pair[0]+'[0-9]+:'+pair[1]+'[0-9]+','g'),target);if(b.kind==='cartão')formula=formula.replace(/DR[0-9]+:DR[0-9]+/g,'DR'+b.first+':DR'+b.end);}
  }
  return formula;
}
function capacityPlans_(book,sheets) {
  const queries=[],plans=sheets.map(sheet=>{
    let blocks;try{blocks=nativeBlocks_(sheet,null);}catch(error){return {sheet,blocks:[],ends:[],error:String(error.message)};}
    const plan={sheet,blocks,ends:[],sourceIndex:queries.length};
    queries.push(quotedMonth_(sheet.properties.title)+'!CA2');
    for(const b of blocks){const first=Math.max(b.first,b.end-5);b.tailIndex=queries.length;queries.push(quotedMonth_(sheet.properties.title)+'!'+columnLetter_(b.description)+first+':'+columnLetter_(b.description)+b.end);if(b.kind==='receita'){b.amountIndex=queries.length;queries.push(quotedMonth_(sheet.properties.title)+'!'+columnLetter_(b.amount)+first+':'+columnLetter_(b.amount)+b.end);}}
    return plan;
  });
  const values=batchValues_(book,queries,true);
  for(const p of plans){if(p.error)continue;p.source=values[p.sourceIndex][0]?.[0]||'';if(!String(p.source).startsWith('=')){p.error='Exportação mensal ausente: '+p.sheet.properties.title;continue;}
    p.corrected=exportForBlocks_(p.source,p.blocks);
    for(const b of p.blocks)if(values[b.tailIndex].some(r=>r[0]!==''&&r[0]!=null)||(b.amountIndex!=null&&values[b.amountIndex].some(r=>typeof r[0]==='number'&&r[0]!==0)))p.ends.push(b.end);
    p.ends=[...new Set(p.ends)].sort((a,b)=>b-a);
  }
  return plans;
}
function cellRequest_(sid,row,column,value){return {updateCells:{start:{sheetId:sid,rowIndex:row-1,columnIndex:column-1},rows:[{values:[{userEnteredValue:{[typeof value==='string'&&value.startsWith('=')?'formulaValue':'stringValue']:value}}]}],fields:'userEnteredValue'}};}

/** Append AFTER existing entries. One atomic request includes native range and export repair. */
function maintainNativeCapacity_(book,id) {
  const sheet=nativeSheet_(book,id),plan=capacityPlans_(book,[sheet])[0],sid=sheet.properties.sheetId;
  if(plan.error)throw Error(plan.error);
  const requests=[];let expanded=false;
  if(plan.ends.length){
    const at=plan.ends[0],add=50,used=nativeIndex_(book).reduce((n,s)=>n+s.properties.gridProperties.rowCount*s.properties.gridProperties.columnCount,0);
    if(used+add*sheet.properties.gridProperties.columnCount>20000000)throw Error('Limite nativo de células; expansão adiada.');
    const band=plan.blocks.filter(b=>b.end===at);
    const seeds=batchValues_(book,band.map(b=>quotedMonth_(sheet.properties.title)+'!'+columnLetter_(b.column)+at+':'+columnLetter_(b.rightmost)+at),true);
    requests.push({insertDimension:{range:{sheetId:sid,dimension:'ROWS',startIndex:at,endIndex:at+add},inheritFromBefore:true}});
    band.forEach((b,i)=>{
      const range={...b.table.range,endRowIndex:at+add};
      requests.push({updateTable:{table:{tableId:b.table.tableId,range},fields:'range'}});
      const source={sheetId:sid,startRowIndex:at-1,endRowIndex:at,startColumnIndex:b.column-1,endColumnIndex:b.rightmost};
      const destination={...source,startRowIndex:at,endRowIndex:at+add};
      for(const pasteType of ['PASTE_FORMAT','PASTE_DATA_VALIDATION'])requests.push({copyPaste:{source,destination,pasteType}});
      (seeds[i][0]||[]).forEach((f,j)=>{if(b.kind==='cartão'&&[122,127,144].includes(b.column+j)&&typeof f==='string'&&f.startsWith('=')&&b.column+j!==b.id&&b.column+j!==b.category)requests.push({copyPaste:{source:{...source,startColumnIndex:b.column+j-1,endColumnIndex:b.column+j},destination:{...destination,startColumnIndex:b.column+j-1,endColumnIndex:b.column+j},pasteType:'PASTE_FORMULA'}});});
      if(b.kind==='fixas'&&b.column===181){const src={sheetId:sid,startRowIndex:at-1,endRowIndex:at,startColumnIndex:146,endColumnIndex:148},dst={...src,startRowIndex:at,endRowIndex:at+add};for(const pasteType of ['PASTE_FORMULA','PASTE_FORMAT','PASTE_DATA_VALIDATION'])requests.push({copyPaste:{source:src,destination:dst,pasteType}});}
      requests.push({updateCells:{range:{sheetId:sid,startRowIndex:at,endRowIndex:at+add,startColumnIndex:b.category-1,endColumnIndex:b.category},rows:Array.from({length:add},(_,i)=>({values:[{userEnteredValue:{formulaValue:autoCategoryFormula_(at+i+1,b)}}]})),fields:'userEnteredValue'}});
    });
    for(const b of plan.blocks){if(b.first-2>=at)b.first+=add;if(b.end>=at)b.end+=add;}
    plan.corrected=exportForBlocks_(plan.source,plan.blocks);expanded=true;
  }
  if(plan.corrected!==plan.source)requests.push(cellRequest_(sid,2,79,plan.corrected));
  if(requests.length){sheetsCall_(book,':batchUpdate','',{requests});invalidateNative_();}
  return {changed:!!requests.length,expanded,more:plan.ends.length>1};
}

/** Only a month with an unavailable counter needs the legacy source-capacity sentinel. */
function maintainSourceCapacity_(book,id){
  const sheet=nativeSheet_(book,id),rows=sheet.properties.gridProperties.rowCount,cols=sheet.properties.gridProperties.columnCount;
  const values=batchValues_(book,[quotedMonth_(sheet.properties.title)+'!GW1:GW'+rows])[0];
  const index=values.findIndex(r=>['DYNAMIC_DETAILS_DEC26_V1','DYNAMIC_DETAILS_V2'].includes(r[0]));
  const needed=index>0?values[index-1]?.[0]:null;
  if(typeof needed!=='number'||!Number.isFinite(needed))throw Error('Sentinela de capacidade indisponível; nenhuma dimensão alterada.');
  if(needed<=rows)return false;
  const target=Math.ceil(needed/50)*50,used=nativeIndex_(book).reduce((n,s)=>n+s.properties.gridProperties.rowCount*s.properties.gridProperties.columnCount,0);
  if(used+(target-rows)*cols>20000000)throw Error('Limite nativo de células.');
  const requests=[{appendDimension:{sheetId:id,dimension:'ROWS',length:target-rows}},
    {copyPaste:{source:{sheetId:id,startRowIndex:rows-1,endRowIndex:rows,startColumnIndex:120,endColumnIndex:184},destination:{sheetId:id,startRowIndex:rows,endRowIndex:target,startColumnIndex:120,endColumnIndex:184},pasteType:'PASTE_FORMAT'}},
    {updateDimensionProperties:{range:{sheetId:id,dimension:'ROWS',startIndex:rows,endIndex:target},properties:{pixelSize:40,hiddenByUser:true},fields:'pixelSize,hiddenByUser'}}];
  sheetsCall_(book,':batchUpdate','',{requests});invalidateNative_();return true;
}

function workState_(){
  const props=PropertiesService.getDocumentProperties().getProperties();let s;try{s=JSON.parse(props[WORK_KEY_]||'null');}catch(_){}
  if(!s||s.version!==AUTOMATION_REVISION_)return {version:AUTOMATION_REVISION_,queue:[],scanRequested:true,lastScan:0,verifyRequested:false};
  s.queue=(s.queue||[]).map(j=>{if(typeof j==='object')return j;try{return JSON.parse(props[WORK_KEY_+'_JOB_'+j]);}catch(_){return {id:j,capacity:true,lateral:true};}});
  return s;
}
function saveWork_(state){
  // Separate small job records avoid the 9 KB limit of one DocumentProperty.
  const props={[WORK_KEY_]:JSON.stringify({...state,queue:state.queue.map(j=>j.id)})};
  for(const job of state.queue)props[WORK_KEY_+'_JOB_'+job.id]=JSON.stringify(job);
  PropertiesService.getDocumentProperties().setProperties(props,false);
}
function queueMonth_(state,id,flags){let job=state.queue.find(j=>j.id===id);if(!job){job={id};state.queue.push(job);}Object.assign(job,flags);return job;}
function lateralState_(head){try{return JSON.parse(head[2]);}catch(_){return null;}}
function lateralCounts_(head){const a=String(head[7]).split('|').map(Number);if(a.length!==2||a.some(n=>!Number.isInteger(n)||n<0))throw Error('Contagem lateral indisponível.');return a;}
function lateralChanged_(sheet,head){const s=lateralState_(head);if(!s||s.revision!==LATERAL_REVISION_)return false;const n=lateralCounts_(head);return s.sheetId!==sheet.properties.sheetId||s.rows!==sheet.properties.gridProperties.rowCount||s.bands!==Math.max(1,Math.ceil(n[0]/3))||s.detailBands!==Math.max(1,Math.ceil(n[1]/10));}
function scanMaintenance_(book,state){
  if(!state.scanRequested&&Date.now()-state.lastScan<86400000)return;
  const heads=readMonthHeads_(book),plans=capacityPlans_(book,heads.map(x=>x.sheet));
  for(const p of plans)if(p.error||p.ends.length||p.corrected!==p.source)queueMonth_(state,p.sheet.properties.sheetId,{capacity:true,lateral:true});
  for(const x of heads){try{if(lateralChanged_(x.sheet,x.head))queueMonth_(state,x.sheet.properties.sheetId,{lateral:true});}catch(_){queueMonth_(state,x.sheet.properties.sheetId,{source:true,lateral:true});}}
  state.lastScan=Date.now();state.scanRequested=false;saveWork_(state);
}
function runMonthQueue_(book,state,options){
  // An interrupted/explicit refresh can leave a queued flag after successful execution.
  // Retire only that flag; never discard other phases or a deliberately forced refresh.
  if(state.queue.some(j=>j.donut&&!j.donutForce)){
    const props=PropertiesService.getDocumentProperties().getProperties();let changed=false;
    for(const job of state.queue){
      if(!job.donut||job.donutForce||props['ACCOUNTS_CHART_THEME_'+job.id]!=='executed-clean16-20261207')continue;
      let result={};try{result=JSON.parse(props['ACCOUNTS_CHART_RESULT_'+job.id]||'{}');}catch(_){}
      if(result.executionSucceeded===true){job.donut=false;changed=true;}
    }
    if(changed){state.queue=state.queue.filter(j=>j.capacity||j.source||j.lateral||j.donut);saveWork_(state);}
  }
  // A resumed palette batch must reach the reference charts before the other months.
  // Preserve FIFO for all other work, including jobs with an actual retry delay.
  if(!options.ids&&state.queue.some(j=>j.donut)){
    const preferred=['DASHBOARD'].map(name=>nativeIndex_(book).find(s=>s.properties.title===name)?.properties.sheetId);
    const rank=j=>j.donut&&preferred.includes(j.id)?preferred.indexOf(j.id):preferred.length;
    state.queue.sort((a,b)=>rank(a)-rank(b));saveWork_(state);
  }
  let writes=0;
  for(const job of [...state.queue]){
    if(Date.now()>options.deadline-12000||writes>=options.maxWrites)break;
    if(options.ids&&!options.ids.includes(job.id))continue;
    if(job.retryAfter&&job.retryAfter>Date.now())continue;
    state.inFlight={id:job.id,phase:job.capacity?'capacity':job.source?'source':job.lateral?'lateral':'donut',at:new Date().toISOString()};saveWork_(state);
    try {
      if(job.capacity){const result=maintainNativeCapacity_(book,job.id);if(result.changed)writes++;job.capacity=result.more;job.lateral=true;saveWork_(state);}
      if(Date.now()>options.deadline-12000||writes>=options.maxWrites){saveWork_(state);break;}
      if(job.source){if(maintainSourceCapacity_(book,job.id))writes++;job.source=false;job.lateral=true;saveWork_(state);}
      if(Date.now()>options.deadline-12000||writes>=options.maxWrites){saveWork_(state);break;}
      if(job.lateral){if(patchLateral_(book,job.id))writes++;job.lateral=false;}
      if(job.donut&&Date.now()<options.deadline-12000&&writes<options.maxWrites){applyDonutTheme_(book,job.id);writes++;job.donut=false;delete job.donutForce;}
      if(!job.capacity&&!job.source&&!job.lateral&&!job.donut)state.queue=state.queue.filter(j=>j.id!==job.id);
      delete job.error;delete job.retryAfter;delete state.inFlight;saveWork_(state);
    }catch(error){invalidateNative_();job.error=String(error.message).replace(/\s+/g,' ').slice(0,160);job.attempts=(job.attempts||0)+1;job.retryAfter=Date.now()+Math.min(3600000,60000*Math.pow(2,Math.min(5,job.attempts)));delete state.inFlight;saveWork_(state);}
  }
  return writes;
}

/** Format only new bands; never rebuild the existing dashboard for a row-count change. */
function lateralDeltaRequests_(sheet,counts,previous){
  const full=buildLateralRequests_(sheet,counts,previous),next=JSON.parse(full.find(r=>r.updateCells?.start.rowIndex===2&&r.updateCells.start.columnIndex===204).updateCells.rows[0].values[0].userEnteredValue.stringValue);
  const pix=sheet.tables.find(t=>t.name.startsWith('tPix')&&t.range.startColumnIndex===120),shift=pix.range.startRowIndex-68;
  const regions=[];
  if(next.bands>previous.bands)regions.push({a:8,b:19,c:306+3*previous.bands,d:306+3*next.bands});
  if(next.detailBands>previous.detailBands)regions.push({a:68+shift,b:79+shift,c:300+3*previous.detailBands,d:300+3*next.detailBands});
  const liveChart=sheet.charts.find(c=>c.spec.basicChart?.chartType==='COLUMN');
  const chartSources=[...(liveChart?.spec.basicChart.domains||[]).flatMap(d=>d.domain?.sourceRange?.sources||[]),...(liveChart?.spec.basicChart.series||[]).flatMap(s=>s.series?.sourceRange?.sources||[])];
  const needsChart=previous.rows!==next.rows&&(chartSources.length<2||chartSources.some(r=>r.endRowIndex!=null&&r.endRowIndex!==next.rows));
  const out=[];
  for(const r of full){
    if(r.appendDimension){out.push(r);continue;}
    if(r.updateCells){const p=r.updateCells.start;
      if(p.rowIndex===2&&p.columnIndex===204)out.push(r);
      else if(regions.some(q=>p.rowIndex>=q.a&&p.rowIndex<q.b&&p.columnIndex>=q.c&&p.columnIndex<q.d)&&p.columnIndex>=300)out.push(r);
      continue;
    }
    if(r.updateChartSpec||r.updateEmbeddedObjectPosition){if(r.updateChartSpec&&needsChart)out.push(r);continue;}
    if(r.repeatCell){const g=r.repeatCell.range;
      for(const q of regions){const a=Math.max(g.startRowIndex,q.a),b=Math.min(g.endRowIndex,q.b),c=Math.max(g.startColumnIndex,q.c),d=Math.min(g.endColumnIndex,q.d);if(a<b&&c<d)out.push({repeatCell:{...r.repeatCell,range:{...g,startRowIndex:a,endRowIndex:b,startColumnIndex:c,endColumnIndex:d},fields:r.repeatCell.fields.replace(/,?userEnteredValue,?/g,'').replace(/^,|,$/g,'')}});}
      continue;
    }
    if(r.updateBorders&&regions.some(q=>r.updateBorders.range.startColumnIndex>=q.c&&r.updateBorders.range.endColumnIndex<=q.d&&r.updateBorders.range.startRowIndex>=q.a&&r.updateBorders.range.endRowIndex<=q.b))out.push(r);
    if(r.updateDimensionProperties){const p=r.updateDimensionProperties.range;if(p.dimension==='COLUMNS'&&p.startIndex>=sheet.properties.gridProperties.columnCount)out.push(r);}
  }
  if(next.end!==previous.end)out.push({updateDimensionProperties:{range:{sheetId:sheet.properties.sheetId,dimension:'COLUMNS',startIndex:Math.min(next.end,previous.end),endIndex:Math.max(next.end,previous.end)},properties:{hiddenByUser:next.end<previous.end},fields:'hiddenByUser'}});
  for(let band=previous.bands;band<next.bands;band++)for(const row of [8,12,16]){
    const c=306+3*band,col=columnLetter_(c+1);
    out.push({addConditionalFormatRule:{index:0,rule:{ranges:[{sheetId:sheet.properties.sheetId,startRowIndex:row,endRowIndex:row+3,startColumnIndex:c,endColumnIndex:c+2}],booleanRule:{condition:{type:'CUSTOM_FORMULA',values:[{userEnteredValue:'=LEN($'+col+'$'+(row+1)+')=0'}]},format:{backgroundColor:{red:1,green:253/255,blue:252/255},textFormat:{foregroundColor:{red:1,green:253/255,blue:252/255}}}}}}});
  }
  return out.filter(r=>!r.repeatCell||!!r.repeatCell.fields);
}
function patchLateral_(book,id){
  const x=readMonthHeads_(book).find(x=>x.sheet.properties.sheetId===id);if(!x||!lateralChanged_(x.sheet,x.head))return false;
  const state=lateralState_(x.head),counts=lateralCounts_(x.head),end=Math.max(306+3*Math.max(1,Math.ceil(counts[0]/3)),300+3*Math.max(1,Math.ceil(counts[1]/10)));
  const used=nativeIndex_(book).reduce((n,s)=>n+s.properties.gridProperties.rowCount*s.properties.gridProperties.columnCount,0);
  if(used+Math.max(0,end-x.sheet.properties.gridProperties.columnCount)*x.sheet.properties.gridProperties.rowCount>20000000)throw Error('Limite nativo de células.');
  const fields='sheets(properties,tables(tableId,name,range),charts(chartId,spec),rowGroups)';
  const meta=sheetsCall_(book,'','includeGridData=false&ranges='+encodeURIComponent(quotedMonth_(x.sheet.properties.title))+'&fields='+encodeURIComponent(fields));
  const sheet=meta.sheets.find(s=>s.properties.sheetId===id),requests=lateralDeltaRequests_(sheet,counts,state);
  sheetsCall_(book,':batchUpdate','',{requests});invalidateNative_();return true;
}
function reportWork_(book,state){
  const result={revision:AUTOMATION_REVISION_,ready:!state.queue.length&&!state.verifyRequested&&!!state.verifiedAt,complete:!state.queue.length,pending:!!state.queue.length,remaining:state.queue.length,verifyRequested:state.verifyRequested,inFlight:state.inFlight||null,errors:state.queue.filter(j=>j.error).map(j=>({sheetId:j.id,error:j.error}))};
  const signature=JSON.stringify(result),key=JSON.stringify([result.ready,result.remaining,result.verifyRequested,result.errors.map(e=>e.sheetId)]);if(key!==state.lastReport){const control=book.getSheetByName('_CONTROLE_EXECUCAO');if(control)control.appendRow([new Date(),'ACCOUNTS_INCREMENTAL_STATUS',AUTOMATION_REVISION_,signature]);state.lastReport=key;saveWork_(state);}
  console.log(signature);return result;
}

/** All anchors in one bounded grid read, with no per-month SpreadsheetApp scans. */
function finishLateralVerification_(book,state){
  if(state.queue.length)return reportWork_(book,state);
  const expected={handleInstalledEdit:'ON_EDIT',handleInstalledChange:'ON_CHANGE',maintainCapacity:'CLOCK',ensureNextYear:'CLOCK'};
  const triggers=ScriptApp.getProjectTriggers().map(t=>({handler:t.getHandlerFunction(),event:String(t.getEventType())}));
  const problems=Object.keys(expected).filter(h=>triggers.filter(t=>t.handler===h).length!==1||!triggers.some(t=>t.handler===h&&t.event===expected[h])).map(h=>'Gatilho: '+h);
  const heads=readMonthHeads_(book),ranges=[];
  for(const x of heads){const sid=x.sheet.properties.sheetId,st=lateralState_(x.head);if(!st||st.revision!==LATERAL_REVISION_||lateralChanged_(x.sheet,x.head))problems.push(x.sheet.properties.title+': capacidade pendente');const pix=nativeBlocks_(x.sheet,null).find(b=>b.kind==='pix');for(const a of ['KU9','KO'+pix.first,'FQ10'])ranges.push(quotedMonth_(x.sheet.properties.title)+'!'+a);}
  const fields='sheets(properties(sheetId,title),merges,data(startRow,startColumn,rowData(values(userEnteredValue,effectiveValue))))';
  const data=sheetsCall_(book,':getByDataFilter','fields='+encodeURIComponent(fields),{dataFilters:ranges.map(a1Range=>({a1Range})),includeGridData:true});
  for(const s of data.sheets){if(!heads.some(x=>x.sheet.properties.sheetId===s.properties.sheetId))continue;let formulas=0;
    for(const d of s.data||[])for(const row of d.rowData||[])for(const c of row.values||[]){if(c.userEnteredValue?.formulaValue?.includes('MAKEARRAY'))formulas++;if(c.effectiveValue?.errorValue)problems.push(s.properties.title+': erro no indicador');}
    if(formulas!==2)problems.push(s.properties.title+': fontes visuais ausentes');
    if(!(s.merges||[]).some(m=>m.startColumnIndex===172&&m.startRowIndex<=9&&m.endRowIndex>9))problems.push(s.properties.title+': mesclagem ausente');
  }
  if(problems.length){state.verificationProblems=problems;saveWork_(state);throw Error(JSON.stringify({revision:AUTOMATION_REVISION_,problems}));}
  const model=heads.find(x=>x.sheet.properties.title==='MODELO MÊS');
  sheetsCall_(book,':batchUpdate','',{requests:[cellRequest_(model.sheet.properties.sheetId,4,205,LATERAL_REVISION_)]});
  const result={revision:AUTOMATION_REVISION_,layoutRevision:LATERAL_REVISION_,spreadsheetId:book.getId(),scriptId:ScriptApp.getScriptId(),checkedSheets:heads.length,triggersPreserved:true,triggers,apiWriteVerified:true,ready:true,time:new Date().toISOString()};
  const props=PropertiesService.getDocumentProperties();props.setProperty('ACCOUNTS_LATERAL_VERIFIED',JSON.stringify(result));state.verifyRequested=false;state.verifiedAt=result.time;delete state.verificationProblems;saveWork_(state);
  const control=book.getSheetByName('_CONTROLE_EXECUCAO');if(control)control.appendRow([new Date(),'ACCOUNTS_LATERAL_INSTALLED',AUTOMATION_REVISION_,JSON.stringify(result)]);
  console.log(JSON.stringify(result));return result;
}

function applyDonutTheme_(book,id,markApplied){
 const props=markApplied===false?null:PropertiesService.getDocumentProperties(),failureKey='ACCOUNTS_CHART_FAILURE_'+id;
 let failure={};try{failure=JSON.parse(props?.getProperty(failureKey)||'{}');}catch(_){}
 if(failure.epoch==='executed-clean16-20261207'&&failure.attempts>=3)return {executionSucceeded:false,blocked:true,attempts:failure.attempts};
 try{
 const sheet=book.getSheetByName(nativeSheet_(book,id).properties.title);
 const chart=sheet.getCharts().find(c=>sheet.getName()==='DASHBOARD'?c.getContainerInfo().getAnchorColumn()===11:c.getContainerInfo().getAnchorColumn()===121);
 if(!chart)throw Error('Gráfico de categorias ausente.');
 // Fixed taxonomy source rows include zero values: a category never changes its color index.
 const colors=Object.keys(ACCOUNTS_TAXONOMY_).map(category=>ACCOUNTS_CHART_COLORS_[category]||ACCOUNTS_TAXONOMY_[category]),slices=Object.fromEntries(colors.map((color,i)=>[i,{color}]));
 sheet.updateChart(chart.modify().asPieChart().setNumHeaders(0).setColors(colors).setOption('pieHole',0.6).setOption('slices',slices).setOption('sliceVisibilityThreshold',0).setOption('pieSliceText','percentage').setOption('pieSliceTextStyle',{fontSize:14,color:'#38202B'}).setOption('fontName','Arial').setOption('fontSize',14).setOption('backgroundColor',{fill:'#FFFDFC',stroke:'#FFFDFC',strokeWidth:0}).setOption('legend',{position:'right',alignment:'center',textStyle:{fontName:'Arial',fontSize:16,color:'#38202B'}}).build());
 SpreadsheetApp.flush();
 const actual=sheet.getCharts().find(c=>c.getChartId()===chart.getChartId());
 const read=actual?chartPaletteReadback_(actual):{matches:null,readbackAvailable:false};
 const result={executionSucceeded:true,chartId:chart.getChartId(),appliedAt:new Date().toISOString(),readbackAvailable:read.readbackAvailable,matches:read.matches,renderingVerified:false};
 if(props){props.setProperty('ACCOUNTS_CHART_THEME_'+id,'executed-clean16-20261207');props.setProperty('ACCOUNTS_CHART_RESULT_'+id,JSON.stringify(result));props.deleteProperty(failureKey);}
 return result;
 }catch(error){
  if(!props)throw error;
  const attempts=failure.epoch==='executed-clean16-20261207'?(failure.attempts||0)+1:1;
  const stopped={epoch:'executed-clean16-20261207',attempts,error:String(error.message).slice(0,160)};props.setProperty(failureKey,JSON.stringify(stopped));
  if(attempts>=3)return {executionSucceeded:false,blocked:true,...stopped};
  throw error;
 }
}

/** Persisted chart options are technical evidence, never a rendering approval. */
function chartPaletteReadback_(chart){
 try{
 const expected=Object.keys(ACCOUNTS_TAXONOMY_).map(k=>ACCOUNTS_CHART_COLORS_[k]||ACCOUNTS_TAXONOMY_[k]);
 const options=chart.getOptions(),raw=options.get('colors');let colors=[];try{colors=JSON.parse(JSON.stringify(raw));}catch(_){}
 const slices=options.get('slices')||{};
 const norm=x=>String(x||'').toLowerCase();
 const arrayMatch=Array.isArray(colors)&&colors.length===expected.length&&colors.every((v,i)=>norm(v)===norm(expected[i]));
 const slicesMatch=expected.every((v,i)=>norm(slices[i]?.color)===norm(v));
 const conflictingSlices=Object.keys(slices).filter(i=>slices[i]?.color&&norm(slices[i].color)!==norm(expected[Number(i)]));
 const readbackAvailable=(Array.isArray(colors)&&colors.length>0)||slicesMatch;
 return {matches:readbackAvailable?((Array.isArray(colors)&&colors.length>0)?arrayMatch&&!conflictingSlices.length:slicesMatch):null,readbackAvailable,colors:colors||[],arrayMatch,slicesMatch,conflictingSlices,legend:options.get('legend'),pieSliceText:options.get('pieSliceText'),renderingVerified:false};
 }catch(error){return {matches:null,readbackAvailable:false,colors:[],readbackError:String(error.message).slice(0,160),renderingVerified:false};}
}

function chartApplicationStatus_(read,job,marker,failure){
 if(job)return String(job.error||'').includes('Paleta não confirmada')?'legacy_readback_error_not_execution_failure':job.error?'execution_retry_pending':'queued';
 if(failure?.epoch==='executed-clean16-20261207'&&failure.attempts>=3)return 'execution_failed_stopped';
 if(marker==='executed-clean16-20261207')return !read.readbackAvailable?'executed_readback_unavailable':read.matches?'executed_options_match':'executed_options_differ_no_auto_retry';
 return !read.readbackAvailable?'readback_unavailable_execution_unknown':read.matches?'options_match_execution_unknown':'options_differ_execution_unknown';
}

/** One presentation-only request; the existing CLOCK resumes the bounded queue. */
function refreshChartPresentation(){
 const lock=LockService.getDocumentLock();if(!lock.tryLock(1000))return {pending:true,reason:'busy'};
 try{const book=SpreadsheetApp.getActiveSpreadsheet(),state=workState_(),props=PropertiesService.getDocumentProperties(),targets=[...monthlyNative_(book),...nativeIndex_(book).filter(s=>s.properties.title==='DASHBOARD')];props.deleteProperty('ACCOUNTS_CHART_THEME_EPOCH');for(const s of targets){props.deleteProperty('ACCOUNTS_CHART_FAILURE_'+s.properties.sheetId);const job=queueMonth_(state,s.properties.sheetId,{donut:true,donutForce:true});if(!job.capacity&&!job.source&&!job.lateral){delete job.error;delete job.retryAfter;}}saveWork_(state);runMonthQueue_(book,state,{deadline:Date.now()+90000,maxWrites:26});return reportWork_(book,state);}finally{lock.releaseLock();}
}

/** Presentation migration only: the existing CLOCK queues outdated palettes once. */
function enqueueChartTheme_(book,state){
 const props=PropertiesService.getDocumentProperties().getProperties();let changed=false;
 if(props.ACCOUNTS_CHART_THEME_EPOCH==='executed-clean16-20261207')return false;
 const targets=[...monthlyNative_(book),...nativeIndex_(book).filter(s=>s.properties.title==='DASHBOARD')];
 for(const s of targets){const id=s.properties.sheetId;let failure={};try{failure=JSON.parse(props['ACCOUNTS_CHART_FAILURE_'+id]||'{}');}catch(_){}
  if(props['ACCOUNTS_CHART_THEME_'+id]!=='executed-clean16-20261207'&&!(failure.epoch==='executed-clean16-20261207'&&failure.attempts>=3)){const job=queueMonth_(state,id,{donut:true});if(String(job.error||'').includes('Paleta não confirmada')){delete job.retryAfter;delete job.error;}changed=true;}}
 if(changed)saveWork_(state);else PropertiesService.getDocumentProperties().setProperty('ACCOUNTS_CHART_THEME_EPOCH','executed-clean16-20261207');return changed;
}

/** Visual fixed-expense controls delegate to the same native input fields. */
function applyFixedProxyEdit_(sheet,range,blocks){
 const block=blocks.find(b=>b.kind==='fixas'&&b.column===181);
 if(!block||range.getLastColumn()<147||range.getColumn()>148)return null;
 const first=Math.max(block.first,range.getRow()),last=Math.min(block.end,range.getLastRow());if(first>last)return null;
 const requests=[],targets=[];
 for(const [from,to] of [[147,185],[148,184]])if(range.getColumn()<=from&&range.getLastColumn()>=from){
  targets.push(to);requests.push({copyPaste:{source:{sheetId:sheet.getSheetId(),startRowIndex:first-1,endRowIndex:last,startColumnIndex:from-1,endColumnIndex:from},destination:{sheetId:sheet.getSheetId(),startRowIndex:first-1,endRowIndex:last,startColumnIndex:to-1,endColumnIndex:to},pasteType:'PASTE_VALUES'}});
  const letter=columnLetter_(to);requests.push({updateCells:{range:{sheetId:sheet.getSheetId(),startRowIndex:first-1,endRowIndex:last,startColumnIndex:from-1,endColumnIndex:from},rows:Array.from({length:last-first+1},(_,i)=>({values:[{userEnteredValue:{formulaValue:'=IF(OR(FY'+(first+i)+'="";'+letter+(first+i)+'="");"";'+letter+(first+i)+')'}}]})),fields:'userEnteredValue'}});
 }
 if(!requests.length)return null;sheetsCall_(sheet.getParent(),':batchUpdate','',{requests});
 if(range.getColumn()>=147&&range.getLastColumn()<=148)return sheet.getRange(first,Math.min(...targets),last-first+1,Math.max(...targets)-Math.min(...targets)+1);
 return sheet.getRange(range.getRow(),range.getColumn(),range.getNumRows(),Math.max(range.getLastColumn(),...targets)-range.getColumn()+1);
}
