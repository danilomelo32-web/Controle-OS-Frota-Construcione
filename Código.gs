const SPREADSHEET_ID = 'COLE_O_ID_DA_NOVA_PLANILHA_AQUI';
const APP_TOKEN = 'COLE_O_MESMO_TOKEN_DO_INDEX_HTML_AQUI';

function doGet(e) {
  if (!validar_(e.parameter.token)) return json_({ok:false,error:'Acesso não autorizado'});
  const data = lerDados_();
  return json_({ok:true,data:data});
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    if (!validar_(body.token)) return json_({ok:false,error:'Acesso não autorizado'});
    if (!body.data || !Array.isArray(body.data.vehicles) || !Array.isArray(body.data.orders))
      return json_({ok:false,error:'Estrutura de dados inválida'});
    gravarDados_(body.data);
    return json_({ok:true,message:'Dados salvos e planilhas atualizadas'});
  } catch (err) {
    return json_({ok:false,error:String(err)});
  }
}

function validar_(token) { return !!token && token === APP_TOKEN; }
function ss_() {
  if (!SPREADSHEET_ID || SPREADSHEET_ID.includes('COLE_O_ID')) throw new Error('Configure o ID da planilha.');
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function lerDados_() {
  const sh = ss_().getSheetByName('DADOS_APP');
  if (!sh || !sh.getRange('A1').getValue()) return {vehicles:[],orders:[]};
  return JSON.parse(sh.getRange('A1').getValue());
}

function gravarDados_(data) {
  const book = ss_();
  let raw = book.getSheetByName('DADOS_APP') || book.insertSheet('DADOS_APP');
  raw.getRange('A1').setValue(JSON.stringify(data));
  raw.hideSheet();

  const vehicles = book.getSheetByName('Veículos') || book.insertSheet('Veículos');
  const orders = book.getSheetByName('Ordens de Serviço') || book.insertSheet('Ordens de Serviço');
  const history = book.getSheetByName('Histórico') || book.insertSheet('Histórico');
  const summary = book.getSheetByName('Resumo') || book.insertSheet('Resumo');

  preencher_(vehicles, ['PLACA','VEÍCULO / MODELO','ANO','KM ATUAL','TIPO','SITUAÇÃO','OBRA / LOCAL DE OPERAÇÃO'],
    data.vehicles.map(v=>[v.plate||'',v.name||'',v.year||'',Number(v.km||0),v.kind||'',v.status||'',v.worksite||'']));
  preencher_(orders, ['Nº O.S.','DATA','PLACA','VEÍCULO','KM','TIPO','PRIORIDADE','DEFEITO / SERVIÇO','OFICINA','PRAZO','STATUS','ORÇAMENTO (R$)','VALOR AUTORIZADO (R$)','VALOR FINAL (R$)','NOTA FISCAL','APROVADOR','ENTRADA OFICINA','CONCLUSÃO','OBSERVAÇÕES'],
    data.orders.map(o=>[o.number||'',o.date||'',o.plate||'',o.vehicleName||'',Number(o.km||0),o.type||'',o.priority||'',o.problem||'',o.shop||'',o.due||'',o.status||'',Number(o.quoteValue||0),Number(o.approvedValue||0),Number(o.finalValue||0),o.invoice||'',o.approver||'',o.entry||'',o.completion||'',o.notes||'']));
  const hist = [];
  data.orders.forEach(o=>(o.history||[]).forEach(h=>hist.push([o.number||'',o.plate||'',o.vehicleName||'',h.date||'',h.event||''])));
  preencher_(history,['Nº O.S.','PLACA','VEÍCULO','DATA / HORA','MOVIMENTAÇÃO'],hist);
  const counts = {};
  ['Aguardando aprovação','Pendente de orçamento','Autorizada','Em manutenção','Concluída','Reprovada','Cancelada'].forEach(s=>counts[s]=data.orders.filter(o=>o.status===s).length);
  summary.clear();
  summary.getRange(1,1,1,2).setValues([['INDICADOR','QUANTIDADE / VALOR']]);
  const done = data.orders.filter(o=>o.status==='Concluída').reduce((a,o)=>a+Number(o.finalValue||0),0);
  const rows=[['Veículos cadastrados',data.vehicles.length],['Total de O.S.',data.orders.length],['Gastos concluídos (R$)',done],...Object.entries(counts)];
  if(rows.length)summary.getRange(2,1,rows.length,2).setValues(rows);
  formatar_(summary,2);
}

function preencher_(sh, headers, rows) {
  sh.clear();
  sh.getRange(1,1,1,headers.length).setValues([headers]);
  if(rows.length) sh.getRange(2,1,rows.length,headers.length).setValues(rows);
  formatar_(sh,headers.length);
  if(sh.getFilter()) sh.getFilter().remove();
  sh.getRange(1,1,Math.max(1,rows.length+1),headers.length).createFilter();
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1,headers.length);
  sh.setRowHeight(1,34);
}
function formatar_(sh, cols) {
  const last=Math.max(sh.getLastRow(),1);
  sh.getRange(1,1,1,cols).setBackground('#202831').setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  if(last>1) {
    sh.getRange(2,1,last-1,cols).setFontColor('#26323C').setVerticalAlignment('middle');
    for(let r=2;r<=last;r++) if(r%2===0) sh.getRange(r,1,1,cols).setBackground('#F0F4F6');
    sh.getRange(2,1,last-1,cols).setBorder(false,false,true,false,false,false,'#D9E1E7',SpreadsheetApp.BorderStyle.SOLID);
  }
  sh.setTabColor('#16877F');
}
function organizarPlanilhasAgora() { gravarDados_(lerDados_()); }
