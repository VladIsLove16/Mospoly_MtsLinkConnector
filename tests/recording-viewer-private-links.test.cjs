'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');

class Sheet {
  constructor(headers,rows) {
    this.rows=[headers.slice(),...rows.map(r=>r.slice())];this.hidden=[];
  }
  getName(){return 'МТС Записи';}
  getLastRow(){return this.rows.length;}
  getLastColumn(){return Math.max(...this.rows.map(r=>r.length));}
  getMaxColumns(){return 100;}
  getMaxRows(){return 50;}
  setFrozenRows(){}
  hideColumns(i){this.hidden.push(i);}
  insertColumnAfter(){}
  appendRow(v){this.rows.push(v.slice());}
  getRange(row,col,height=1,width=1){
    const sheet=this;
    return {
      getDisplayValue(){return String(sheet.rows[row-1]?.[col-1]??'');},
      getDisplayValues(){return Array.from({length:height},(_,i)=>
        Array.from({length:width},(_,j)=>String(sheet.rows[row+i-1]?.[col+j-1]??'')));},
      getValues(){return Array.from({length:height},(_,i)=>
        Array.from({length:width},(_,j)=>sheet.rows[row+i-1]?.[col+j-1]??''));},
      setValue(v){while(sheet.rows.length<row)sheet.rows.push([]);
        sheet.rows[row-1][col-1]=v;return this;},
      setValues(values){values.forEach((a,i)=>a.forEach((v,j)=>{
        while(sheet.rows.length<row+i)sheet.rows.push([]);
        sheet.rows[row+i-1][col+j-1]=v;
      }));return this;},
      setNumberFormat(){return this;},setFontWeight(){return this;}
    };
  }
}
function fixture(){
  const headers=['Дисциплина','Аккаунт','ID сессии','ID записи','Дата записи',
    'Название записи','Статус конвертации','ID конвертации','MP4 ссылка',
    'Размер MP4, байт','Google Drive','Комментарий','Длительность записи, с',
    'Размер исходной записи, байт','Прогресс конвертации, %',
    'Яндекс: статус','Яндекс: путь','Яндекс: операция','Яндекс: размер, байт',
    'Яндекс: размер, МБ','Яндекс: ссылка','Яндекс: ошибка'];
  const row=()=>Array(headers.length).fill('');
  const first=row(); first[0]='Управление программными проектами';
  first[2]='26589061196';first[3]='2132598915';first[4]='2026-10-22 16:08:27';
  first[6]='completed';first[9]=74924714;
  first[15]='Загружено';first[16]='disk:/MTS-Link-Recordings/Управление программными проектами_2132598915.mp4';
  first[18]=74924714;first[19]=74.924714;
  const second=row();second[0]='Технологии ИИ';second[2]='26723704740';
  second[3]='2134732151';second[4]='2026-10-23 16:42:05';
  second[6]='completed';second[15]='Загружено';
  second[16]='disk:/MTS-Link-Recordings/Технологии ИИ_2134732151.mp4';
  second[18]=7045944;
  const sh=new Sheet(headers,[first,second]),calls=[],alerts=[];
  const sandbox={
    mtsRoomsNormalize_:v=>String(v||'').toLowerCase().trim(),
    mtsRoomsApi_:(method,uri)=>{
      calls.push([method,uri]);
      const id=/id=(\d+)/.exec(uri)?.[1];
      if(id==='2132598915')return [{id:2132598915,
        eventSession:{id:26589061196},link:'https://events.webinar.ru/example/55/record-new/2132598915'}];
      if(id==='2134732151')return [{id:2134732151,
        eventSession:{id:26723704740},link:'https://my.mts-link.ru/j/185585765/26723704740/record-new/26519018423'}];
      throw Error('Unexpected API '+uri);
    },
    mtsRoomsItems_:data=>data,
    mtsBulkRows_:()=>[2,3],
    mtsRoomsError_:e=>{throw e;},
    SpreadsheetApp:{
      getActiveSpreadsheet:()=>({getSheetByName:()=>sh}),
      getActiveSheet:()=>sh,
      getUi:()=>({alert:message=>alerts.push(message)})
    }
  };
  const ctx=vm.createContext(sandbox);
  for(const filename of ['Config.js','Recordings.js','StorageYandex.js','RecordingReconcile.js'])
    vm.runInContext(fs.readFileSync(path.join(__dirname,'../src/'+filename),'utf8'),ctx);
  ctx.mtsBulkLock_=fn=>fn();
  return {ctx,sh,calls,alerts};
}
test('links use MTS viewer from records, never converted MP4 download',()=>{
  const f=fixture();
  assert.equal(f.ctx.mtsRecViewLink_('https://events.webinar.ru/u/12/record-new/99'),
    'https://events.webinar.ru/u/12/record-new/99');
  assert.equal(f.ctx.mtsRecViewLink_('https://events-storage.webinar.ru/api-storage/download/file.mp4'),'');
  assert.equal(f.ctx.mtsRecViewLink_('https://evil.example.org/record-new/99'),'');
  assert.equal(f.ctx.mtsRecViewLink_('https://webinar.ru.evil.org/file'),'');
  assert.equal(f.ctx.mtsRecViewLink_('javascript:alert(1)'),'');
  const fields=f.ctx.mtsRecSourceFields_({id:1,link:'https://events.webinar.ru/u/a/record-new/99'});
  assert.equal(fields['МТС: просмотр записи'],'https://events.webinar.ru/u/a/record-new/99');
});
test('historical completed uploads gain private per-file links without publishing',()=>{
  const f=fixture();
  f.ctx.mtsRecSheet_();
  f.ctx.mtsYdEnsureColumns_(f.sh);
  const cols=f.ctx.mtsRecColumns_(f.sh),field=cols['яндекс: открыть файл']-1;
  const expected='https://disk.yandex.ru/client/disk/MTS-Link-Recordings/'+
    encodeURIComponent('Управление программными проектами_2132598915.mp4');
  assert.equal(f.sh.rows[1][field],expected);
  assert.match(f.sh.rows[2][field],/^https:\/\/disk\.yandex\.ru\/client\/disk\//);
  assert.equal(f.sh.rows[1][cols['яндекс: ссылка']-1],'');
  assert.deepEqual(f.calls,[],'no external calls during historical backfill');
  assert.equal(f.ctx.mtsYdPrivateLink_('disk:/folder/../secret.mp4'),'');
  assert.equal(f.ctx.mtsYdPrivateLink_('disk:/folder//file.mp4'),'');
});
test('refresh obtains exact record by id and session, does not enable record sharing',()=>{
  const f=fixture();
  f.ctx.mtsRecRefreshViewerLinksSelected();
  const c=f.ctx.mtsRecColumns_(f.sh),field=c['мтс: просмотр записи']-1;
  assert.match(f.sh.rows[1][field],/record-new\/2132598915$/);
  assert.equal(f.sh.rows[2][field],
    'https://my.mts-link.ru/185585765/26723704740/record-new/26519018423/record-file/2134732151');
  const recordReads=f.calls.filter(([,uri])=>uri.startsWith('records?'));
  assert.equal(recordReads.length,2);
  for(const [method,uri] of recordReads){
    assert.equal(method,'get');
    assert.match(uri,/^records\?from=/);
    assert.match(uri,/&id=\d+&limit=10$/);
    assert.doesNotMatch(uri,/share|publish/);
  }
});
test('already verified file gets a private link but never writes a public link',()=>{
  const f=fixture();
  f.ctx.mtsRecSheet_();f.ctx.mtsYdEnsureColumns_(f.sh);
  const c=f.ctx.mtsRecContext_(f.sh,2),cols=f.ctx.mtsRecColumns_(f.sh);
  f.ctx.mtsYdConfirmFile_(c,{type:'file',size:74924714});
  assert.equal(c.get('Яндекс: статус'),'Загружено');
  assert.match(c.get('Яндекс: открыть файл'),/^https:\/\/disk.yandex.ru\/client\/disk/);
  assert.equal(c.get('Яндекс: ссылка'),'');
  assert.throws(()=>f.ctx.mtsYdConfirmFile_(c,{type:'file',size:1}),/Несовпадение размера/);
});

test('new record with same viewer URL is added without a misleading link',()=>{
  const f=fixture();f.ctx.mtsRecSheet_();
  const firstLink='https://my.mts-link.ru/j/57009065/27121321464/record-new/26662411563';
  const rows=f.sh.rows,cols=f.ctx.mtsRecColumns_(f.sh);
  rows[1][cols['мтс: просмотр записи']-1]=firstLink;
  const before=f.sh.getLastRow();
  f.ctx.Logger={log:()=>{}};
  f.ctx.mtsRecAppend_(f.sh,{
    'ID записи':'999999991','ID сессии':'26589061196',
    'МТС: просмотр записи':firstLink,'Дисциплина':'Методология DevOps'
  });
  assert.equal(f.sh.getLastRow(),before+1);
  assert.equal(rows.at(-1)[cols['мтс: просмотр записи']-1],'');
  assert.equal(rows.at(-1)[cols['id записи']-1],'999999991');
});

test('missing-only reconciliation is blocked from reintroducing an existing duplicate URL',()=>{
  const f=fixture();f.ctx.mtsRecSheet_();
  const firstLink='https://my.mts-link.ru/j/57009065/27121321464/record-new/26662411563';
  const cols=f.ctx.mtsRecColumns_(f.sh);
  f.sh.rows[1][cols['мтс: просмотр записи']-1]=firstLink;
  const c=f.ctx.mtsRecContext_(f.sh,3);
  assert.throws(()=>c.set('МТС: просмотр записи',firstLink),/Одинаковая ссылка/);
  assert.equal(c.get('МТС: просмотр записи'),'');
});

test('permanent meeting viewer URL links to the precise record ID, not the common landing page',()=>{
  const f=fixture(),link=f.ctx.mtsRecSpecificViewerUrl_({
    id:2172890851,eventSession:{id:26984390372},
    link:'https://my.mts-link.ru/j/185585765/26984390372/record-new/26519018423'
  });
  assert.equal(link,
    'https://my.mts-link.ru/185585765/26984390372/record-new/26519018423/record-file/2172890851');
  const other=f.ctx.mtsRecSpecificViewerUrl_({
    id:2172890852,eventSession:{id:26984390372},
    link:'https://my.mts-link.ru/j/185585765/26984390372/record-new/26519018423'
  });
  assert.notEqual(link,other,'same permanent meeting must not get same file URL');
  assert.equal(f.ctx.mtsRecSpecificViewerUrl_({
    id:2172890851,eventSession:{id:100},
    link:'https://my.mts-link.ru/j/185585765/26984390372/record-new/26519018423'
  }),link,'URL room token can differ from API eventSession.id');
  assert.equal(f.ctx.mtsRecSpecificViewerUrl_({
    id:2172890851,eventSession:{id:26984390372},
    link:link.replace('/record-file/2172890851','/record-file/999999999')
  }),'','file ID mismatch is rejected');
});
