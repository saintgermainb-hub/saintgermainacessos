/* Saint Center · Acessos — servidor (Google Apps Script)
   Cada acesso é uma PASTA (Suporte, Suporte 01, Rastreio 02, Supervisão…) com responsável e os logins de cada sistema.
   Quem vê: a coordenação (DONAS) vê e edita todas; cada pessoa vê só a pasta ligada ao login dela, sem editar.
   Login: usa a sessão do Saint Center (mesmo token).
   Senhas: gravadas criptografadas na planilha; a chave fica nas Propriedades do script. A tela só recebe uma senha
   quando a pessoa clica para ver ou copiar.
   Sistema GERAL (Reclame Aqui, Appmax…): login e senha únicos, guardados no próprio sistema. A pasta guarda só a liberação;
   trocar a senha geral vale na hora para todas as pastas liberadas.
   Para atualizar: cole tudo, salve e vá em Implantar > Gerenciar implantações > lápis > Nova versão > Implantar. */

const SC_API = 'https://script.google.com/macros/s/AKfycbyWR9ceeCuNbgk_yjyzn-8mCQwCgpSVpFrn3gvsS2HGniMxP14pNNmVIRXLGqP8_F3g/exec';
const DONAS = ['karine'];
const SISTEMAS_INICIAIS = ['Google','Bling','Nuvem','SaintTrocas','SaintDesk','Estoca','Boxlink','Total','Loggi','Mandaê','FreteBarato','J&T','Maglog'];

/* ---------- entrada ---------- */
function doGet(){ return ContentService.createTextOutput('Saint Center · Acessos: servidor ativo.'); }
function doPost(e){
  let out;
  try{
    const b = JSON.parse(e.postData.contents);
    const f = Object.prototype.hasOwnProperty.call(API, b.fn) && API[b.fn];
    if(!f) throw new Error('Função inválida. Atualize a página (F5).');
    const a = b.args || [];
    out = { ok:true, resultado: f(quem(a[0]), ...a.slice(1)) };
  }catch(err){ out = { ok:false, erro: String((err && err.message) || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- sessão (valida no Saint Center) ---------- */
function quem(token){
  if(!token) throw new Error('Sessão expirou. Entre de novo pelo Saint Center.');
  const cache = CacheService.getScriptCache();
  const k = 'v2_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token)).slice(0,40);
  const c = cache.get(k);
  if(c) return JSON.parse(c);
  const r = UrlFetchApp.fetch(SC_API, { method:'post', contentType:'text/plain;charset=utf-8',
    payload: JSON.stringify({ fn:'eu', args:[token] }), muteHttpExceptions:true, followRedirects:true });
  let j; try{ j = JSON.parse(r.getContentText()); }catch(_){ throw new Error('Não consegui conferir seu login no Saint Center. Tente de novo.'); }
  if(!j.ok) throw new Error(j.erro || 'Sessão expirou. Entre de novo pelo Saint Center.');
  const u = (j.resultado && j.resultado.usuario) || j.resultado;
  if(!u || !u.login) throw new Error('Sessão expirou. Entre de novo pelo Saint Center.');
  if(u.ativo === false) throw new Error('Seu acesso está desativado.');
  const eu = { login:String(u.login), nome:String(u.nome || u.login), dona: DONAS.indexOf(String(u.login)) >= 0, gestao: !!u.centerAdmin };
  cache.put(k, JSON.stringify(eu), 300);
  return eu;
}
function soDona(eu){ if(!eu.dona) throw new Error('Só a coordenação pode fazer isso.'); }

/* ---------- planilha ---------- */
let _ss;
function ss(){
  if(_ss) return _ss;
  const p = PropertiesService.getScriptProperties(), id = p.getProperty('PLANILHA');
  if(id){ _ss = abrirSegura_(id); if(!_ss) throw new Error('Os dados deste sistema estão indisponíveis agora. Nada foi apagado: tente de novo em alguns minutos ou avise a coordenação.'); return _ss; }
  _ss = SpreadsheetApp.create('Saint Center · Acessos (banco de dados — não editar)');
  p.setProperty('PLANILHA', _ss.getId());
  return _ss;
}
/* Proteção: se a planilha registrada não abrir, tenta 3 vezes e PARA. Nunca cria outra vazia no lugar. */
function abrirSegura_(id){
  for(let t = 0; t < 3; t++){ try{ return SpreadsheetApp.openById(id); }catch(_){ if(t < 2) Utilities.sleep(800 * (t + 1)); } }
  return null;
}
const ABAS = { Pastas:['id','dados'], Sistemas:['id','dados'], Equipe:['id','dados'], Historico:['data','nome','acao','onde'] };
const _abas = {};
function aba(nome){
  if(_abas[nome]) return _abas[nome];
  let sh = ss().getSheetByName(nome);
  if(!sh){ sh = ss().insertSheet(nome); sh.appendRow(ABAS[nome]); sh.setFrozenRows(1); }
  return (_abas[nome] = sh);
}
function ler(nome){
  const sh = aba(nome), n = sh.getLastRow();
  if(n < 2) return [];
  return sh.getRange(2,1,n-1,2).getValues().filter(r => r[0] !== '').map(r => JSON.parse(r[1]));
}
function gravar(nome, obj){
  const sh = aba(nome), n = sh.getLastRow();
  const ids = n > 1 ? sh.getRange(2,1,n-1,1).getValues().map(r => String(r[0])) : [];
  const i = ids.indexOf(String(obj.id));
  if(i >= 0) sh.getRange(i+2,1,1,2).setValues([[String(obj.id), JSON.stringify(obj)]]);
  else sh.appendRow([String(obj.id), JSON.stringify(obj)]);
}
function registrar(eu, acao, onde){ aba('Historico').appendRow([new Date(), eu.nome, acao, String(onde || '').slice(0,300)]); }
function travar(fn){ const l = LockService.getScriptLock(); if(!l.tryLock(20000)) throw new Error('Muitas gravações agora. Tente de novo em instantes.'); try{ return fn(); } finally{ l.releaseLock(); } }

/* ---------- criptografia das senhas ---------- */
let _chave;
function chave(){
  if(_chave) return _chave;
  const p = PropertiesService.getScriptProperties();
  _chave = p.getProperty('CHAVE');
  if(!_chave){ _chave = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('CHAVE', _chave); }
  return _chave;
}
function fluxo(iv, n){ let out = [], i = 0; while(out.length < n){ out = out.concat(Utilities.computeHmacSha256Signature(iv + ':' + i, chave())); i++; } return out; }
function cifra(t){
  if(!t) return '';
  const iv = Utilities.getUuid(), b = Utilities.newBlob(String(t)).getBytes(), k = fluxo(iv, b.length);
  return 'enc:' + iv + ':' + Utilities.base64Encode(b.map((x,i) => x ^ k[i]));
}
function decifra(s){
  if(!s) return '';
  if(String(s).indexOf('enc:') !== 0) return String(s);
  const p = String(s).split(':'), b = Utilities.base64Decode(p[2]), k = fluxo(p[1], b.length);
  return Utilities.newBlob(b.map((x,i) => x ^ k[i])).getDataAsString();
}

/* ---------- regras ---------- */
const txt = (v, max) => String(v == null ? '' : v).trim().slice(0, max || 200);
const novoId = l => l + Date.now().toString(36) + Math.floor(Math.random() * 1e6).toString(36);
function url(v){ v = txt(v, 600); if(!v) return ''; if(!/^https?:\/\//i.test(v)) v = 'https://' + v.replace(/^\/+/, ''); if(!/^https?:\/\/[^\s\/]+\.[^\s]+$/i.test(v)) throw new Error('Esse link não parece válido.'); return v; }
const podeVer = (eu, p) => eu.dona || (!p.fora && !!p.login && p.login === eu.login);
function pastaDe(eu, id){
  const p = ler('Pastas').find(x => x.id === String(id));
  if(!p || !podeVer(eu, p)) throw new Error('Pasta não encontrada.');
  return p;
}
/* tira as senhas antes de mandar para a tela */
function semSenha(p, l){
  l = l || sistemas();
  const c = Object.assign({}, p); delete c.tirados;
  c.acessos = (p.acessos || []).map(a => {
    const s = l.find(x => x.id === a.sis);
    return s && s.geral ? { id:a.id, sis:a.sis, usuario:s.usuario || '', tem:!!s.senha, geral:true } : { id:a.id, sis:a.sis, usuario:a.usuario, tem:!!a.senha };
  });
  return c;
}
function sisSemSenha(s){ const c = Object.assign({}, s); delete c.senha; c.tem = !!(s.geral && s.senha); if(!s.geral) delete c.usuario; return c; }
function sistemas(){
  let l = ler('Sistemas');
  if(!l.length){ l = SISTEMAS_INICIAIS.map((n,i) => ({ id:'s'+(i+1), nome:n, ativo:true, ordem:i })); l.forEach(s => gravar('Sistemas', s)); }
  return l;
}

/* ---------- funções chamadas pela tela ---------- */
const API = {
  carregar(eu){
    const todas = ler('Pastas'), pastas = todas.filter(p => podeVer(eu, p));
    const tds = sistemas(); let sis = tds;
    if(!eu.dona){ const usados = {}; pastas.forEach(p => (p.acessos || []).forEach(a => usados[a.sis] = 1)); sis = sis.filter(s => usados[s.id]); }
    return {
      eu, versao:3, sistemas:sis.map(sisSemSenha), pastas:pastas.map(p => semSenha(p, tds)),
      equipe: eu.dona ? ler('Equipe').filter(x => !x.fora) : [],
      // nome e setor do time, usados pela Agenda e por Pessoas e acessos (sem e-mail e sem senha)
      posicoes: eu.dona || eu.gestao ? todas.filter(p => !p.fora && p.resp).map(p => ({ id:p.id, setor:p.grupo, resp:p.resp, status:'ativo' })) : [],
      compart: []
    };
  },

  senha(eu, pastaId, acessoId, acao){
    const p = pastaDe(eu, pastaId), a = (p.acessos || []).find(x => x.id === String(acessoId));
    if(!a) throw new Error('Acesso não encontrado.');
    const s = sistemas().find(x => x.id === a.sis);
    registrar(eu, acao === 'copiar' ? 'Copiou senha' : 'Viu senha', p.nome + ' · ' + (s ? s.nome : ''));
    return decifra(s && s.geral ? s.senha : a.senha);
  },

  /* senha geral de um sistema, vista na aba Sistemas e links */
  senhaSistema(eu, id){
    soDona(eu);
    const s = sistemas().find(x => x.id === String(id)); if(!s || !s.geral) throw new Error('Sistema não encontrado.');
    registrar(eu, 'Viu senha', s.nome + ' · senha geral');
    return decifra(s.senha);
  },

  salvarPasta(eu, d){
    soDona(eu); d = d || {};
    return travar(() => {
      const todas = ler('Pastas');
      const at = d.id ? todas.find(x => x.id === String(d.id)) : null;
      if(d.id && !at) throw new Error('Pasta não encontrada.');
      const p = at || { id:novoId('p'), acessos:[], criada:new Date().toISOString() };
      const antes = at ? { resp:at.resp || '', login:at.login || '' } : null;
      ['nome','grupo','email','resp','login'].forEach(k => { if(d[k] !== undefined) p[k] = txt(d[k], 160); });
      if(d.ordem !== undefined) p.ordem = Number(d.ordem) || 0;
      if(!p.nome) throw new Error('Dê um nome para a pasta.');
      if(!p.grupo) p.grupo = p.nome.replace(/\s*\d+$/, '');
      if(todas.some(x => x.id !== p.id && !x.fora && x.nome.toLowerCase() === p.nome.toLowerCase())) throw new Error('Já existe uma pasta com esse nome.');
      if(p.login){ const o = todas.find(x => x.id !== p.id && !x.fora && x.login === p.login); if(o) throw new Error('Esse login já abre a pasta ' + o.nome + '.'); }
      gravar('Pastas', p);
      registrar(eu, !antes ? 'Criou pasta' : antes.resp !== (p.resp || '') ? 'Trocou responsável' : 'Editou pasta', p.nome + (p.resp ? ' · ' + p.resp : ''));
      return semSenha(p);
    });
  },

  salvarAcesso(eu, pastaId, d){
    soDona(eu); d = d || {};
    return travar(() => {
      const p = pastaDe(eu, pastaId); p.acessos = p.acessos || [];
      const s = sistemas().find(x => x.id === String(d.sis)); if(!s) throw new Error('Escolha o sistema.');
      let a = d.id ? p.acessos.find(x => x.id === String(d.id)) : null;
      if(d.id && !a) throw new Error('Acesso não encontrado.');
      if(s.geral && p.acessos.some(x => x !== a && x.sis === s.id)) throw new Error(s.nome + ' já está liberado nesta pasta.');
      const novo = !a; if(novo){ a = { id:novoId('a') }; p.acessos.push(a); }
      a.sis = s.id;
      if(s.geral){ if(novo) a.usuario = ''; } // login e senha vêm do sistema
      else a.usuario = txt(d.usuario, 200);
      if(!s.geral && typeof d.senha === 'string' && d.senha !== '') a.senha = cifra(d.senha.slice(0, 500)); // vazia = mantém a atual
      gravar('Pastas', p);
      registrar(eu, novo ? 'Incluiu acesso' : 'Editou acesso', p.nome + ' · ' + s.nome);
      return semSenha(p);
    });
  },

  /* sai da pasta, mas fica guardado na planilha */
  tirarAcesso(eu, pastaId, acessoId){
    soDona(eu);
    return travar(() => {
      const p = pastaDe(eu, pastaId), i = (p.acessos || []).findIndex(x => x.id === String(acessoId));
      if(i < 0) throw new Error('Acesso não encontrado.');
      const a = p.acessos.splice(i, 1)[0]; p.tirados = (p.tirados || []).concat(Object.assign({ em:new Date().toISOString() }, a)).slice(-40);
      gravar('Pastas', p);
      const s = sistemas().find(x => x.id === a.sis); registrar(eu, 'Tirou acesso', p.nome + ' · ' + (s ? s.nome : ''));
      return semSenha(p);
    });
  },

  excluirPasta(eu, id, sim){
    soDona(eu);
    return travar(() => {
      const p = pastaDe(eu, id);
      if(sim) p.fora = new Date().toISOString();
      else{
        if(ler('Pastas').some(x => x.id !== p.id && !x.fora && (x.nome.toLowerCase() === p.nome.toLowerCase() || (p.login && x.login === p.login)))) throw new Error('Já existe outra pasta com esse nome ou login.');
        delete p.fora;
      }
      gravar('Pastas', p); registrar(eu, sim ? 'Excluiu pasta' : 'Recuperou pasta', p.nome);
      return semSenha(p);
    });
  },

  salvarSistema(eu, d){
    soDona(eu); d = d || {};
    return travar(() => {
      const l = sistemas(), nome = txt(d.nome, 80); if(!nome) throw new Error('Dê um nome para o sistema.');
      if(l.some(x => x.id !== d.id && x.nome.toLowerCase() === nome.toLowerCase())) throw new Error('Esse sistema já está na lista.');
      const s = d.id ? l.find(x => x.id === String(d.id)) : { id:novoId('s'), ordem:l.length };
      if(!s) throw new Error('Sistema não encontrado.');
      const novo = !d.id; s.nome = nome; s.link = url(d.link); s.ativo = d.ativo !== false;
      if(d.geral !== undefined) s.geral = !!d.geral;
      if(s.geral){
        if(d.usuario !== undefined) s.usuario = txt(d.usuario, 200);
        if(typeof d.senha === 'string' && d.senha !== '') s.senha = cifra(d.senha.slice(0, 500)); // vazia = mantém a atual
      }
      gravar('Sistemas', s); registrar(eu, novo ? 'Incluiu sistema' : 'Editou sistema', s.nome + (s.geral ? ' · login geral' : ''));
      return sisSemSenha(s);
    });
  },

  salvarPessoa(eu, nome, fora){
    soDona(eu); nome = txt(nome, 80); if(!nome) throw new Error('Escreva o nome.');
    return travar(() => {
      const l = ler('Equipe'); let x = l.find(e => e.nome.toLowerCase() === nome.toLowerCase());
      if(fora && !x) throw new Error('Pessoa não encontrada.');
      if(!x){ x = { id:novoId('e'), nome }; l.push(x); }
      if(fora) x.fora = true; else delete x.fora;
      gravar('Equipe', x);
      return l.filter(e => !e.fora);
    });
  },

  historico(eu){
    soDona(eu);
    const sh = aba('Historico'), n = sh.getLastRow(); if(n < 2) return [];
    const ini = Math.max(2, n - 299);
    return sh.getRange(ini,1,n-ini+1,4).getValues().reverse()
      .map(r => ({ quando:Utilities.formatDate(new Date(r[0]), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm'), quem:r[1], acao:r[2], alvo:r[3] }));
  }
};
