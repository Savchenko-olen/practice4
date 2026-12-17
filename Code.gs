const HABITS_SHEET = 'Habits';
const CHECKS_SHEET = 'Checks';
function setupProject() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw Error('Запусти из редактора таблицы');
  PropertiesService
    .getScriptProperties()
    .setProperty('SPREADSHEET_ID', ss.getId());
  let habits = ss.getSheetByName(HABITS_SHEET);
  if (!habits) habits = ss.insertSheet(HABITS_SHEET);
  if (!habits.getLastRow()) {
    habits.appendRow([
      'id',
      'name',
      'active',
      'created_at'
    ]);
  }
  let checks = ss.getSheetByName(CHECKS_SHEET);
  if (!checks) checks = ss.insertSheet(CHECKS_SHEET);
  if (!checks.getLastRow()) {
    checks.appendRow([
      'habit_id',
      'date',
      'done'
    ]);
  }
  return 'Готово';
}
function getDB_() {
  const id = PropertiesService
    .getScriptProperties()
    .getProperty('SPREADSHEET_ID');
  return SpreadsheetApp.openById(id);
}
function today_() {
  const db = getDB_();
  return Utilities.formatDate(
    new Date(),
    db.getSpreadsheetTimeZone(),
    'yyyy-MM-dd'
  );
}
function normalizeDate_(value, timezone) {
  if (value instanceof Date) {
    return Utilities.formatDate(
      value,
      timezone,
      'yyyy-MM-dd'
    );
  }
  return String(value).trim();
}
function clearTodayChecks_(sheet, rows, id, date, timezone) {
  for (let i = rows.length - 1; i >= 1; i--) {
    if (
      String(rows[i][0]) === String(id) &&
      normalizeDate_(rows[i][1], timezone) === date &&
      rows[i][2] === true
    ) {
      sheet.deleteRow(i + 1);
    }
  }
}
function doGet(){
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('Смена');
}
function locked_(work){
  const lock=LockService.getScriptLock();
  lock.waitLock(10000);
  try { return work(); }
  finally { lock.releaseLock(); }
}
function addHabit(name){
  name=String(name||'').trim();
  if(!name||name.length>80||name.startsWith('='))throw Error('Нужно 1–80 символов, без = в начале');
  return locked_(()=>{
    getDB_().getSheetByName(HABITS_SHEET).appendRow(['H'+Utilities.getUuid(),name,true,new Date()]);
    SpreadsheetApp.flush();
    return getHabits();
  });
}
function getHabits(){
  const db=getDB_(), tz=db.getSpreadsheetTimeZone(), date=today_();
  const checks=db.getSheetByName(CHECKS_SHEET).getDataRange().getValues().slice(1);
  const completed=new Set(checks.filter(row=>row[2]===true&&normalizeDate_(row[1],tz)===date).map(row=>String(row[0])));
  // Номер закрепляется до сортировки. Повторный /done 2 снимает ту же отметку.
  return db.getSheetByName(HABITS_SHEET).getDataRange().getValues().slice(1)
    .filter(row=>row[2]===true)
    .map((row,i)=>({id:String(row[0]),name:String(row[1]),number:i+1,done:completed.has(String(row[0]))}))
    .sort((a,b)=>Number(a.done)-Number(b.done)||a.number-b.number);
}
function toggleHabit(id){
  return locked_(()=>{
    const db=getDB_(), sheet=db.getSheetByName(CHECKS_SHEET);
    const date=today_(), tz=db.getSpreadsheetTimeZone();
    if(!getHabits().some(h=>h.id===id))throw Error('Нет такого дела');
    const rows=sheet.getDataRange().getValues();
    if(rows.some(r=>String(r[0])===id&&normalizeDate_(r[1],tz)===date&&r[2]===true)){
      clearTodayChecks_(sheet,rows,id,date,tz);
    }else sheet.appendRow([id,date,true]);
    SpreadsheetApp.flush();
    return getHabits();
  });
}
function archiveHabitRow_(sheet, row) {
  // Скрываем привычку из общего списка и сохраняем её историю в Checks.
  sheet.getRange(row, 3).setValue(false);
  SpreadsheetApp.flush();
}
function deleteHabit(id) {
  return locked_(() => {
    const sheet = getDB_().getSheetByName(HABITS_SHEET);
    const rows = sheet.getDataRange().getValues().slice(1);
    const index = rows.findIndex(row => String(row[0]) === id && row[2] === true);
    if (index !== -1) archiveHabitRow_(sheet, index + 2);
    return getHabits();
  });
}
function deleteHabitByNumber_(number) {
  return locked_(() => {
    const sheet = getDB_().getSheetByName(HABITS_SHEET);
    const rows = sheet.getDataRange().getValues().slice(1);
    // Как в getHabits, считаем только активные строки в порядке таблицы.
    let activeNumber = 0;
    const index = rows.findIndex(row => row[2] === true && ++activeNumber === number);
    if (index === -1) return false;
    archiveHabitRow_(sheet, index + 2);
    return true;
  });
}
function exportForAI(){
  const db=getDB_(), tz=db.getSpreadsheetTimeZone(), today=today_();
  // Считаем календарные даты в часовом поясе таблицы.
  const start=new Date(Date.parse(today+'T00:00:00Z')-6*86400000).toISOString().slice(0,10);
  const days=new Map(getHabits().map(h=>[h.id,{name:h.name,dates:new Set()}]));
  for(const [id,value,done] of db.getSheetByName(CHECKS_SHEET).getDataRange().getValues().slice(1)){
    const day=normalizeDate_(value,tz);
    if(done===true&&day>=start&&day<=today&&days.has(String(id)))days.get(String(id)).dates.add(day);
  }
  return ['Разбери неделю с '+start+' по '+today+'.',...Array.from(days.values(),h=>h.name+' — '+h.dates.size+'/7'),
    'Что удаётся? Где есть пропуски? Предложи один шаг на следующую неделю.'].join('\n');
}
function telegramToken_(){
  const token=PropertiesService.getScriptProperties().getProperty('TELEGRAM_TOKEN');
  if(!token)throw Error('Заполните TELEGRAM_TOKEN');
  return token;
}
function api_(method,body){
  const token=telegramToken_();
  try{
    const response=UrlFetchApp.fetch('https://api.telegram.org/bot'+token+'/'+method,{
      method:'post',contentType:'application/json',payload:JSON.stringify(body),muteHttpExceptions:true
    });
    const data=JSON.parse(response.getContentText());
    if(data.ok)return data.result;
  }catch(e){}
  throw Error('Telegram не подтвердил '+method+'. Проверь настройки.');
}
function sendTelegram_(chatId,text){
  const chars=Array.from(text);
  for(let i=0;i<chars.length;i+=2000)api_('sendMessage',{chat_id:chatId,text:chars.slice(i,i+2000).join('')});
}
function sendHabitList_(chatId,onlyOpen=false){
  const items=getHabits(),done=items.filter(h=>h.done).length;
  const lines=items.filter(h=>!onlyOpen||!h.done).map(h=>(h.done?'✓ ':'○ ')+h.number+'. '+h.name);
  sendTelegram_(chatId,['Смена · '+done*10+' XP сегодня',...lines.length?lines:['Список пуст']].join('\n'));
}
function toggleHabitByNumber_(number){
  const item=getHabits().find(h=>h.number===number);
  if(!item)return false;
  toggleHabit(item.id);
  return true;
}
function hasSeenTelegramUpdate_(id){
  return locked_(()=>{
    const p=PropertiesService.getScriptProperties();
    const seen=JSON.parse(p.getProperty('SEEN')||'[]');
    if(seen.includes(id))return true;
    p.setProperty('SEEN',JSON.stringify([...seen.slice(-199),id]));
    return false;
  });
}
function doPost(e){
  const ok=HtmlService.createHtmlOutput('ok');
  try{
    const u=JSON.parse(e.postData.contents), m=u.message;
    if(!Number.isSafeInteger(u.update_id)||!m||!m.chat||!m.text||hasSeenTelegramUpdate_(u.update_id))return ok;
    const chat=m.chat.id, parts=m.text.trim().split(/\s+/);
    const command=parts.shift().split('@')[0], arg=parts.join(' ');
    if(command==='/start')sendTelegram_(chat,'/add текст — новое дело\n/list — все\n/left — осталось\n/done номер — переключить\n/delete номер — удалить дело\n/ai — итоги');
    else if(command==='/list'||command==='/left')sendHabitList_(chat,command==='/left');
    else if(command==='/ai')sendTelegram_(chat,exportForAI());
    else if(command==='/add'){
      if(!arg||arg.length>80||arg.startsWith('='))sendTelegram_(chat,'Пример: /add Прогулка (до 80 символов)');
      else{addHabit(arg);sendTelegram_(chat,'Добавлено: '+arg)}
    }else if(command==='/delete'){
      if(/^[1-9]\d*$/.test(arg)&&deleteHabitByNumber_(Number(arg)))sendHabitList_(chat);
      else sendTelegram_(chat,'Укажи номер из /list. Например: /delete 2');
    }else if(command==='/done'&&/^[1-9]\d*$/.test(arg)&&toggleHabitByNumber_(Number(arg)))sendHabitList_(chat);
    else sendTelegram_(chat,command==='/done'?'Укажи номер из /list':'Команды в /start');
  }catch(err){console.error('Не удалось обработать обновление. Проверь таблицу и настройки бота.')}
  return ok;
}
function setTelegramWebhook(){
  if(!SpreadsheetApp.getActiveSpreadsheet())throw Error('Запускается из редактора');
  const url=PropertiesService.getScriptProperties().getProperty('WEB_APP_URL');
  if(!/^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(url))throw Error('Проверь WEB_APP_URL');
  console.log(api_('setWebhook',{url})?'Webhook установлен':'Проверь адрес');
}
function checkTelegramWebhook(){
  if(!SpreadsheetApp.getActiveSpreadsheet())throw Error('Запускается из редактора');
  const {pending_update_count,last_error_message}=api_('getWebhookInfo',{});
  console.log(JSON.stringify({pending_update_count,last_error_message}));
}
