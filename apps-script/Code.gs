// 貼到原本的私人 Google 試算表：擴充功能 > Apps Script。
// 以擁有者身分部署為網頁應用程式，存取權限選「任何人」。
// 只輸出指定的監測欄位；不公開整份試算表。
function doGet(e) {
  const p=(e&&e.parameter)||{};
  const cb=p.callback||'';
  if(cb && !/^radwatch_[a-zA-Z0-9_]+$/.test(cb)) return ContentService.createTextOutput('Invalid callback');
  let out;
  try {
    const ss=SpreadsheetApp.getActiveSpreadsheet();
    if(!ss) throw Error('請將程式綁定至監測試算表');
    const sources=['核一廠乾貯','核二廠乾貯','臺北市監測網','核安會全國監測網'];
    const clean=rows=>rows.filter(r=>sources.includes(r[0])&&r[1]);
    const read=(name,start,num,cols)=>{const s=ss.getSheetByName(name);if(!s) return [];const n=Math.min(num,s.getLastRow()-start+1);return n>0?s.getRange(start,1,n,cols).getDisplayValues():[];};
    if(p.source && p.station){
      if(!sources.includes(p.source)) throw Error('Invalid source');
      const days=[1,7,30].includes(Number(p.days))?Number(p.days):1;
      const s=ss.getSheetByName('歷史監測紀錄');
      const start=Math.max(2,s.getLastRow()-days*77*48-500);
      const cutoff=Date.now()-days*86400000;
      const rows=read('歷史監測紀錄',start,s.getLastRow()-start+1,9).filter(r=>r[0]===p.source&&r[1]===p.station&&Date.parse(r[4].replace(' ','T')+'+08:00')>=cutoff);
      out={history:rows,mode:'live'};
    }else{
      const cache=CacheService.getScriptCache();
      const hit=cache.get('radwatch_v1');
      if(hit) out=JSON.parse(hit);
      else{
        const latest=clean(read('最新監測數據',2,1000,9));
        const casks=read('乾貯護箱監測',2,2,12).filter(r=>['核一廠','核二廠'].includes(r[0]));
        out={latest,casks,mode:'live'};
        const str=JSON.stringify(out);
        if(str.length<45000)cache.put('radwatch_v1',str,45);
      }
    }
  }catch(err){out={error:'資料暫時無法讀取'};}
  const json=JSON.stringify(out).replace(/</g,'\\u003c').replace(/\u2028/g,'\\u2028').replace(/\u2029/g,'\\u2029');
  return ContentService.createTextOutput(cb?cb+'('+json+');':json).setMimeType(cb?ContentService.MimeType.JAVASCRIPT:ContentService.MimeType.JSON);
}
