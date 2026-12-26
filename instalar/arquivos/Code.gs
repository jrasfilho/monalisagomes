/**
 * Agenda da Mona v2: link de agendamento para pacientes + painel da Monalisa.
 * Google Apps Script (grátis), na conta Google dela, sobre o Google Agenda.
 *
 * - Cada dia da semana tem períodos (blocos) de CONSULTÓRIO ou DOMICILIAR.
 * - Bloco "flexível": se estiver vazio, aceita o outro tipo (ex.: manhã de consultório sem
 *   ninguém pode receber um domiciliar).
 * - Entre dois atendimentos em lugares diferentes, respeita o tempo de deslocamento
 *   calculado pelo Google Maps (+ margem). Sem atendimento antes, o horário é livre.
 */

const TZ = 'America/Maceio';
const PROP_CFG = 'MONA_CFG_V2';
const PROP_KEY = 'MONA_ADMIN_KEY';
const PROP_SHEET = 'MONA_SHEET_ID';
const CENTRO = { lat: -10.9472, lng: -37.0731 }; // Aracaju

const DEFAULT_CONFIG = {
  calendarId: 'primary',
  clinica: { nome: 'Clínica HIB', endereco: '', lat: null, lng: null },
  duracao: { consultorio: 60, domiciliar: 60 },
  passoMin: 10,            // de quanto em quanto tempo oferecer horários
  margemDeslocMin: 10,     // somada ao tempo do Maps
  deslocPadraoMin: 30,     // quando um compromisso não tem endereço
  antecedenciaMin: 180,    // não oferecer horários antes disso
  diasAbertos: 21,
  raioKm: 30,              // atende até essa distância do centro de Aracaju
  whatsapp: 'https://wa.me/message/JAMPS2BXXSYCP1',
  configurado: false,      // vira true quando ela termina a configuração inicial no painel
  // turnos que ela liga e desliga em cada dia da semana
  turnos: { manha: { ini: '07:00', fim: '12:00' }, tarde: { ini: '13:00', fim: '17:00' }, noite: { ini: '17:00', fim: '21:00' } },
  // 0 = domingo ... 6 = sábado. EXEMPLO: ela ajusta no painel.
  grade: {
    '1': [{ ini: '07:00', fim: '12:00', modo: 'consultorio', flex: true }, { ini: '17:00', fim: '21:00', modo: 'domiciliar', flex: false }],
    '2': [{ ini: '07:00', fim: '12:00', modo: 'consultorio', flex: true }, { ini: '17:00', fim: '21:00', modo: 'domiciliar', flex: false }],
    '3': [{ ini: '07:00', fim: '12:00', modo: 'consultorio', flex: true }, { ini: '17:00', fim: '21:00', modo: 'domiciliar', flex: false }],
    '4': [{ ini: '07:00', fim: '12:00', modo: 'consultorio', flex: true }, { ini: '17:00', fim: '21:00', modo: 'domiciliar', flex: false }],
    '5': [{ ini: '07:00', fim: '12:00', modo: 'consultorio', flex: true }, { ini: '17:00', fim: '21:00', modo: 'domiciliar', flex: false }],
    '6': [{ ini: '08:00', fim: '12:00', modo: 'domiciliar', flex: false }]
  }
};

const MODOS = { consultorio: 'Consultório', domiciliar: 'Domiciliar' };

/* ================= Web app ================= */

/** Chave do painel: a da instalação pelo site (arquivo Chave.gs) ou a criada por configurar(). */
function chaveAdmin_() {
  const k = PropertiesService.getScriptProperties().getProperty(PROP_KEY);
  if (k) return k;
  return typeof CHAVE_INICIAL === 'string' && CHAVE_INICIAL.length >= 16 ? CHAVE_INICIAL : null;
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  const chave = chaveAdmin_();
  const admin = chave && p.admin && p.admin === chave;
  const t = HtmlService.createTemplateFromFile(admin ? 'Admin' : 'Agendar');
  t.chave = admin ? chave : '';
  return t.evaluate()
    .setTitle(admin ? 'Agenda da Mona' : 'Agendar com a Dra. Monalisa Gomes')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Rode UMA vez pelo editor: cria a chave do painel e a planilha de agendamentos. */
function configurar() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty(PROP_KEY)) props.setProperty(PROP_KEY, Utilities.getUuid().replace(/-/g, '').slice(0, 16));
  if (!props.getProperty(PROP_SHEET)) {
    // na cópia da planilha "Agenda da Mona" os agendamentos ficam numa aba dela mesma
    const ativa = SpreadsheetApp.getActive();
    const ss = ativa || SpreadsheetApp.create('Agendamentos · Dra. Monalisa');
    let aba = ss.getSheetByName('Agendamentos');
    if (!aba) aba = ativa ? ss.insertSheet('Agendamentos') : ss.getSheets()[0].setName('Agendamentos');
    if (!aba.getLastRow()) aba.appendRow(['Criado em', 'Data', 'Hora', 'Tipo', 'Nome', 'WhatsApp', 'Nascimento', 'Endereço', 'Bairro', 'Queixa', 'ID do evento']);
    props.setProperty(PROP_SHEET, ss.getId());
  }
  Logger.log('Painel: <URL do app>/exec?admin=' + props.getProperty(PROP_KEY));
  Logger.log('Planilha: https://docs.google.com/spreadsheets/d/' + props.getProperty(PROP_SHEET));
}

/* ================= Configuração ================= */

function getConfig_() {
  const raw = PropertiesService.getScriptProperties().getProperty(PROP_CFG);
  const base = JSON.parse(JSON.stringify(DEFAULT_CONFIG));
  return raw ? Object.assign(base, JSON.parse(raw)) : base;
}

function configPublica() {
  const c = getConfig_();
  return { clinica: c.clinica.nome, clinicaEndereco: c.clinica.endereco, duracao: c.duracao, whatsapp: c.whatsapp, diasAbertos: c.diasAbertos };
}

function adminGetConfig(chave) { checarChave_(chave); return getConfig_(); }

function adminSalvarConfig(chave, cfg) {
  checarChave_(chave);
  const limpo = {
    calendarId: String(cfg.calendarId || 'primary'),
    clinica: { nome: String(cfg.clinica && cfg.clinica.nome || 'Clínica').trim(), endereco: String(cfg.clinica && cfg.clinica.endereco || '').trim(), lat: null, lng: null },
    duracao: { consultorio: int_(cfg.duracao && cfg.duracao.consultorio, 15, 240), domiciliar: int_(cfg.duracao && cfg.duracao.domiciliar, 15, 240) },
    passoMin: int_(cfg.passoMin, 5, 60),
    margemDeslocMin: int_(cfg.margemDeslocMin, 0, 120),
    deslocPadraoMin: int_(cfg.deslocPadraoMin, 0, 180),
    antecedenciaMin: int_(cfg.antecedenciaMin, 0, 4320),
    diasAbertos: int_(cfg.diasAbertos, 1, 60),
    raioKm: int_(cfg.raioKm, 5, 200),
    whatsapp: String(cfg.whatsapp || DEFAULT_CONFIG.whatsapp),
    configurado: !!cfg.configurado,
    turnos: {},
    grade: {}
  };
  ['manha', 'tarde', 'noite'].forEach(function (k) {
    const t = cfg.turnos && cfg.turnos[k], p = DEFAULT_CONFIG.turnos[k];
    limpo.turnos[k] = t && /^\d\d:\d\d$/.test(t.ini) && /^\d\d:\d\d$/.test(t.fim) && t.ini < t.fim ? { ini: t.ini, fim: t.fim } : { ini: p.ini, fim: p.fim };
  });
  Object.keys(cfg.grade || {}).forEach(function (d) {
    const blocos = (cfg.grade[d] || []).filter(function (b) {
      return /^\d\d:\d\d$/.test(b.ini) && /^\d\d:\d\d$/.test(b.fim) && b.ini < b.fim && MODOS[b.modo];
    }).map(function (b) { return { ini: b.ini, fim: b.fim, modo: b.modo, flex: !!b.flex }; })
      .sort(function (a, b) { return a.ini < b.ini ? -1 : 1; });
    if (blocos.length) limpo.grade[d] = blocos;
  });
  const antes = getConfig_().clinica;
  if (limpo.clinica.endereco && antes.endereco === limpo.clinica.endereco && antes.lat != null) {
    limpo.clinica.lat = antes.lat; limpo.clinica.lng = antes.lng; // mesmo endereço: não consulta o mapa de novo
  } else if (limpo.clinica.endereco) {
    const g = geocodificar_(limpo.clinica.endereco);
    if (!g) throw new Error('Não encontrei o endereço da clínica no mapa. Confira rua, número e bairro.');
    limpo.clinica.lat = g.lat; limpo.clinica.lng = g.lng;
  }
  CalendarApp.getCalendarById(limpo.calendarId) || erro_('Agenda do Google não encontrada.');
  PropertiesService.getScriptProperties().setProperty(PROP_CFG, JSON.stringify(limpo));
  return limpo;
}

function adminAgendas(chave) {
  checarChave_(chave);
  const pad = CalendarApp.getDefaultCalendar().getId();
  return CalendarApp.getAllOwnedCalendars().map(function (c) { return { id: c.getId(), nome: c.getName(), principal: c.getId() === pad }; });
}

function adminLinks(chave) {
  checarChave_(chave);
  const url = ScriptApp.getService().getUrl();
  const sheet = PropertiesService.getScriptProperties().getProperty(PROP_SHEET);
  return { paciente: url, planilha: sheet ? 'https://docs.google.com/spreadsheets/d/' + sheet : '' };
}

/* ================= Endereços e deslocamento ================= */

function geocodificar_(endereco) {
  const chave = 'geo:' + norm_(endereco);
  const cache = CacheService.getScriptCache();
  const hit = cache.get(chave);
  if (hit) return JSON.parse(hit);
  const r = Maps.newGeocoder().setRegion('br').setLanguage('pt-BR').geocode(endereco);
  if (!r || r.status !== 'OK' || !r.results.length) return null;
  const loc = r.results[0].geometry.location;
  const out = { lat: loc.lat, lng: loc.lng, formatado: r.results[0].formatted_address };
  cache.put(chave, JSON.stringify(out), 21600);
  return out;
}

/** Paciente informa o endereço; devolve as coordenadas para calcular horários. */
function localizar(end) {
  const cfg = getConfig_();
  const rua = String(end && end.rua || '').trim(), bairro = String(end && end.bairro || '').trim();
  if (!rua || !bairro) throw new Error('Informe a rua com número e o bairro.');
  const g = geocodificar_(rua + ', ' + bairro + ', Aracaju - SE, Brasil');
  if (!g) throw new Error('Não encontrei esse endereço no mapa. Confira a rua, o número e o bairro.');
  if (distKm_(g, CENTRO) > cfg.raioKm) throw new Error('Esse endereço fica fora da área de atendimento domiciliar. Chame no WhatsApp para combinar.');
  return g;
}

function distKm_(a, b) {
  const R = 6371, dLat = (b.lat - a.lat) * Math.PI / 180, dLng = (b.lng - a.lng) * Math.PI / 180;
  const x = Math.sin(dLat / 2) * Math.sin(dLat / 2) + Math.cos(a.lat * Math.PI / 180) * Math.cos(b.lat * Math.PI / 180) * Math.sin(dLng / 2) * Math.sin(dLng / 2);
  return 2 * R * Math.asin(Math.sqrt(x));
}

/** Minutos de deslocamento entre dois locais (null = local desconhecido). */
function deslocamento_(a, b, cfg) {
  if (!a || !b) return cfg.deslocPadraoMin;
  if (distKm_(a, b) < 0.2) return 0;
  const k = 'rota:' + [a.lat, a.lng, b.lat, b.lng].map(function (v) { return Number(v).toFixed(3); }).join(',');
  const cache = CacheService.getScriptCache();
  const hit = cache.get(k);
  let min;
  if (hit) min = Number(hit);
  else {
    try {
      const d = Maps.newDirectionFinder().setOrigin(a.lat, a.lng).setDestination(b.lat, b.lng)
        .setMode(Maps.DirectionFinder.Mode.DRIVING).getDirections();
      min = Math.ceil(d.routes[0].legs[0].duration.value / 60);
    } catch (e) {
      min = Math.ceil(distKm_(a, b) * 3); // ~20 km/h na cidade, se o Maps falhar
    }
    cache.put(k, String(min), 21600);
  }
  return min + cfg.margemDeslocMin;
}

/* ================= Agenda ================= */

function calendario_(cfg) { return CalendarApp.getCalendarById(cfg.calendarId) || CalendarApp.getDefaultCalendar(); }

function localDoEvento_(ev, cfg) {
  const modo = ev.getTag('mona_modo');
  if (modo === 'consultorio') return cfg.clinica.lat != null ? { lat: cfg.clinica.lat, lng: cfg.clinica.lng } : null;
  const lat = ev.getTag('mona_lat'), lng = ev.getTag('mona_lng');
  if (lat && lng) return { lat: Number(lat), lng: Number(lng) };
  const loc = String(ev.getLocation() || '').trim();
  if (!loc) return null;
  if (cfg.clinica.nome && norm_(loc).indexOf(norm_(cfg.clinica.nome)) >= 0 && cfg.clinica.lat != null) return { lat: cfg.clinica.lat, lng: cfg.clinica.lng };
  return geocodificar_(loc.indexOf('Aracaju') >= 0 ? loc : loc + ', Aracaju - SE');
}

function eventosDoDia_(cal, dia, cfg) {
  const ini = new Date(dia); ini.setHours(0, 0, 0, 0);
  const fim = new Date(ini); fim.setDate(fim.getDate() + 1);
  return cal.getEvents(ini, fim).filter(function (e) { return !e.isAllDayEvent(); })
    .map(function (e) { return { ev: e, inicio: e.getStartTime(), fim: e.getEndTime(), titulo: e.getTitle(), modo: e.getTag('mona_modo') || '' }; })
    .sort(function (a, b) { return a.inicio - b.inicio; });
}

/** Blocos do dia em que o tipo pedido pode entrar. */
function blocosAceitos_(cfg, dia, modo, evs) {
  const blocos = cfg.grade[String(dia.getDay())] || [];
  return blocos.filter(function (b) {
    if (b.modo === modo) return true;
    if (!b.flex) return false;
    const bi = hora_(dia, b.ini), bf = hora_(dia, b.fim);
    return !evs.some(function (e) { return e.modo !== 'bloqueio' && e.inicio < bf && e.fim > bi; }); // bloco vazio
  });
}

/** Dias (próximos N) que têm algum período para esse tipo de atendimento. */
function diasDisponiveis(modo) {
  if (!MODOS[modo]) throw new Error('Tipo de atendimento inválido.');
  const cfg = getConfig_();
  const out = [];
  const hoje = new Date(); hoje.setHours(0, 0, 0, 0);
  for (let i = 0; i < cfg.diasAbertos; i++) {
    const d = new Date(hoje); d.setDate(d.getDate() + i);
    const blocos = cfg.grade[String(d.getDay())] || [];
    if (blocos.some(function (b) { return b.modo === modo || b.flex; })) {
      out.push({ data: fmt_(d, 'yyyy-MM-dd'), dia: SEMANA[d.getDay()], num: fmt_(d, 'dd'), mes: MESES[d.getMonth()] });
    }
  }
  return out;
}

/** Horários livres num dia. local = {lat,lng} do paciente (domiciliar). */
function horarios(pedido) {
  const cfg = getConfig_();
  return calcularHorarios_(cfg, pedido).map(function (h) { return fmt_(h, 'HH:mm'); });
}

function calcularHorarios_(cfg, pedido) {
  const modo = pedido.modo;
  if (!MODOS[modo]) throw new Error('Tipo de atendimento inválido.');
  const dia = Utilities.parseDate(pedido.data, TZ, 'yyyy-MM-dd');
  const dur = cfg.duracao[modo];
  const local = modo === 'consultorio'
    ? (cfg.clinica.lat != null ? { lat: cfg.clinica.lat, lng: cfg.clinica.lng } : null)
    : (pedido.local && pedido.local.lat != null ? { lat: Number(pedido.local.lat), lng: Number(pedido.local.lng) } : erro_('Informe o endereço antes.'));
  const cal = calendario_(cfg);
  const evs = eventosDoDia_(cal, dia, cfg);
  const blocos = blocosAceitos_(cfg, dia, modo, evs);
  const reais = evs.filter(function (e) { return e.modo !== 'bloqueio'; });
  const limite = new Date(Date.now() + cfg.antecedenciaMin * 60000);
  const locs = {};
  const localDe = function (e) { const k = e.ev.getId() + e.inicio.getTime(); if (!(k in locs)) locs[k] = localDoEvento_(e.ev, cfg); return locs[k]; };
  const livres = [];
  blocos.forEach(function (b) {
    const fimBloco = hora_(dia, b.fim);
    for (let t = hora_(dia, b.ini); t.getTime() + dur * 60000 <= fimBloco.getTime(); t = new Date(t.getTime() + cfg.passoMin * 60000)) {
      const ini = t, fim = new Date(t.getTime() + dur * 60000);
      if (ini < limite) continue;
      if (evs.some(function (e) { return e.inicio < fim && e.fim > ini; })) continue;
      const ant = reais.filter(function (e) { return e.fim <= ini; }).pop();
      const prox = reais.filter(function (e) { return e.inicio >= fim; })[0];
      if (ant && (ini - ant.fim) / 60000 < deslocamento_(localDe(ant), local, cfg)) continue;
      if (prox && (prox.inicio - fim) / 60000 < deslocamento_(local, localDe(prox), cfg)) continue;
      livres.push(ini);
    }
  });
  return livres;
}

/** Cria o agendamento. Revalida o horário com trava para não marcar dois no mesmo lugar. */
function agendar(d) {
  if (d && d.site) return { ok: true }; // campo-isca contra robôs
  const cfg = getConfig_();
  const modo = d.modo;
  if (!MODOS[modo]) throw new Error('Tipo de atendimento inválido.');
  const nome = String(d.nome || '').trim();
  const tel = String(d.tel || '').replace(/\D/g, '');
  if (nome.length < 3) throw new Error('Informe seu nome completo.');
  if (tel.length < 10 || tel.length > 13) throw new Error('Informe um WhatsApp com DDD.');
  if (!d.consentimento) throw new Error('Para agendar, autorize o uso dos seus dados para o atendimento.');
  if (modo === 'domiciliar' && !(d.local && d.local.lat != null)) throw new Error('Informe o endereço do atendimento.');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const livres = calcularHorarios_(cfg, { modo: modo, data: d.data, local: d.local }).map(function (h) { return fmt_(h, 'HH:mm'); });
    if (livres.indexOf(d.hora) < 0) throw new Error('Esse horário acabou de ser ocupado. Escolha outro, por favor.');
    const ini = Utilities.parseDate(d.data + ' ' + d.hora, TZ, 'yyyy-MM-dd HH:mm');
    const fim = new Date(ini.getTime() + cfg.duracao[modo] * 60000);
    const endTxt = modo === 'domiciliar'
      ? [d.endereco.rua, d.endereco.complemento, d.endereco.bairro, 'Aracaju - SE'].filter(Boolean).join(', ')
      : [cfg.clinica.nome, cfg.clinica.endereco].filter(Boolean).join(', ');
    const desc = [
      MODOS[modo] + ' · agendado pelo link',
      'WhatsApp: ' + tel,
      d.nascimento ? 'Nascimento: ' + d.nascimento : '',
      modo === 'domiciliar' && d.endereco.referencia ? 'Referência: ' + d.endereco.referencia : '',
      d.queixa ? 'Queixa: ' + String(d.queixa).slice(0, 500) : ''
    ].filter(Boolean).join('\n');
    const ev = calendario_(cfg).createEvent((modo === 'domiciliar' ? '🏠 ' : '🏥 ') + nome, ini, fim, { location: endTxt, description: desc });
    ev.setTag('mona_modo', modo);
    ev.setTag('mona_tel', tel);
    if (modo === 'domiciliar') { ev.setTag('mona_lat', String(d.local.lat)); ev.setTag('mona_lng', String(d.local.lng)); ev.setTag('mona_bairro', d.endereco.bairro); }
    registrar_([new Date(), d.data, d.hora, MODOS[modo], nome, tel, d.nascimento || '', modo === 'domiciliar' ? endTxt : cfg.clinica.nome, modo === 'domiciliar' ? d.endereco.bairro : '', d.queixa || '', ev.getId()]);
    return {
      ok: true,
      quando: SEMANA_LONGA[ini.getDay()] + ', ' + fmt_(ini, 'dd/MM') + ' às ' + fmt_(ini, 'HH:mm'),
      onde: modo === 'domiciliar' ? endTxt : [cfg.clinica.nome, cfg.clinica.endereco].filter(Boolean).join(', '),
      whatsapp: cfg.whatsapp
    };
  } finally {
    lock.releaseLock();
  }
}

function registrar_(linha) {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty(PROP_SHEET);
  try {
    if (!id) {
      const nova = SpreadsheetApp.create('Agendamentos · Dra. Monalisa');
      nova.getSheets()[0].setName('Agendamentos').appendRow(['Criado em', 'Data', 'Hora', 'Tipo', 'Nome', 'WhatsApp', 'Nascimento', 'Endereço', 'Bairro', 'Queixa', 'ID do evento']);
      id = nova.getId(); props.setProperty(PROP_SHEET, id);
    }
    const ss = SpreadsheetApp.openById(id); (ss.getSheetByName('Agendamentos') || ss.getSheets()[0]).appendRow(linha);
  } catch (e) { console.error(e); }
}

/* ================= Painel: o dia dela ================= */

function adminDia(chave, dataISO) {
  checarChave_(chave);
  const cfg = getConfig_();
  const dia = Utilities.parseDate(dataISO, TZ, 'yyyy-MM-dd');
  const evs = eventosDoDia_(calendario_(cfg), dia, cfg);
  const reais = evs.filter(function (e) { return e.modo !== 'bloqueio'; });
  const paradas = reais.map(function (e) { return e.ev.getLocation(); }).filter(String);
  let rota = '';
  if (paradas.length > 1) {
    rota = 'https://www.google.com/maps/dir/?api=1&travelmode=driving&destination=' + encodeURIComponent(paradas[paradas.length - 1]) +
      '&waypoints=' + encodeURIComponent(paradas.slice(0, -1).join('|'));
  }
  const blocos = (cfg.grade[String(dia.getDay())] || []).map(function (b) {
    return { ini: b.ini, fim: b.fim, modo: b.modo, flex: !!b.flex };
  });
  const locs = reais.map(function (e) { try { return localDoEvento_(e.ev, cfg); } catch (x) { return null; } });
  let trajeto = null;
  try { trajeto = trajetoDoDia_(cfg, reais, locs); } catch (x) { trajeto = null; }
  const campo = function (desc, rot) { const m = String(desc || '').match(new RegExp('^' + rot + ': (.*)$', 'm')); return m ? m[1] : ''; };
  return {
    blocos: blocos, rota: rota, trajeto: trajeto,
    eventos: evs.map(function (e) {
      const base = { id: e.ev.getId(), inicio: fmt_(e.inicio, 'HH:mm'), fim: fmt_(e.fim, 'HH:mm'), modo: e.modo };
      if (e.modo === 'bloqueio') return Object.assign(base, { titulo: String(e.titulo).replace(/^⛔\s*/u, '') });
      const i = reais.indexOf(e);
      let desloc = null; // minutos de carro desde o atendimento anterior (sem a folga)
      if (i > 0 && locs[i - 1] && locs[i]) {
        try {
          desloc = distKm_(locs[i - 1], locs[i]) < 0.2 ? 0
            : Math.max(0, deslocamento_(locs[i - 1], locs[i], cfg) - cfg.margemDeslocMin);
        } catch (x) { desloc = null; }
      }
      const desc = e.ev.getDescription ? e.ev.getDescription() : '';
      return Object.assign(base, {
        titulo: String(e.titulo).replace(/^(🏠|🏥)\s*/u, ''), local: e.ev.getLocation(), bairro: e.ev.getTag('mona_bairro') || '',
        tel: e.ev.getTag('mona_tel') || '', desloc: desloc,
        queixa: campo(desc, 'Queixa'), referencia: campo(desc, 'Referência'), nascimento: campo(desc, 'Nascimento')
      });
    })
  };
}

/**
 * Rota do dia para o painel: as paradas em ordem (atendimentos seguidos no mesmo lugar viram
 * uma parada só), o tempo e a distância de carro entre elas e um mapa em imagem.
 */
function trajetoDoDia_(cfg, reais, locs) {
  const pontos = [];
  reais.forEach(function (e, i) {
    const loc = locs[i]; if (!loc) return;
    const ult = pontos[pontos.length - 1];
    if (ult && distKm_(ult.loc, loc) < 0.2) { ult.fim = e.fim; ult.nomes.push(String(e.titulo).replace(/^(🏠|🏥)\s*/u, '')); return; }
    pontos.push({ loc: loc, ini: e.inicio, fim: e.fim, modo: e.modo, nomes: [String(e.titulo).replace(/^(🏠|🏥)\s*/u, '')],
      lugar: e.modo === 'consultorio' ? cfg.clinica.nome : (e.ev.getTag('mona_bairro') || String(e.ev.getLocation() || '').split(',').slice(-3, -2).join('').trim() || 'Endereço') });
  });
  if (!pontos.length) return null;
  let pernas = [], linha = '';
  if (pontos.length > 1) {
    const chave = 'trajeto:' + pontos.map(function (p) { return p.loc.lat.toFixed(4) + ',' + p.loc.lng.toFixed(4); }).join('|');
    const cache = CacheService.getScriptCache(), hit = cache.get(chave);
    if (hit) { const c = JSON.parse(hit); pernas = c.pernas; linha = c.linha; }
    else {
      try {
        const df = Maps.newDirectionFinder().setOrigin(pontos[0].loc.lat, pontos[0].loc.lng)
          .setDestination(pontos[pontos.length - 1].loc.lat, pontos[pontos.length - 1].loc.lng)
          .setMode(Maps.DirectionFinder.Mode.DRIVING);
        pontos.slice(1, -1).forEach(function (p) { df.addWaypoint(p.loc.lat, p.loc.lng); });
        const r = df.getDirections().routes[0];
        linha = r.overview_polyline ? r.overview_polyline.points : '';
        pernas = r.legs.map(function (l) { return { min: Math.ceil(l.duration.value / 60), km: Math.round(l.distance.value / 100) / 10 }; });
      } catch (x) { // sem o Maps: estimativa pela distância em linha reta
        pernas = pontos.slice(1).map(function (p, i) { const d = distKm_(pontos[i].loc, p.loc); return { min: Math.ceil(d * 3), km: Math.round(d * 13) / 10 }; });
      }
      cache.put(chave, JSON.stringify({ pernas: pernas, linha: linha }), 21600);
    }
  }
  let mapa = '';
  try {
    const sm = Maps.newStaticMap().setSize(640, 400).setLanguage('pt-BR').setMobile(true);
    if (linha) { sm.setPathStyle(5, '0x225176DD', null); sm.addPath(linha); }
    pontos.forEach(function (p, i) {
      sm.setMarkerStyle(Maps.StaticMap.MarkerSize.MID, p.modo === 'consultorio' ? '0xE7A9A0' : '0xF2C230', String(i + 1));
      sm.addMarker(p.loc.lat, p.loc.lng);
    });
    mapa = 'data:image/png;base64,' + Utilities.base64Encode(sm.getBlob().getBytes());
  } catch (x) { mapa = ''; }
  return {
    mapa: mapa, pernas: pernas,
    pontos: pontos.map(function (p) { return { ini: fmt_(p.ini, 'HH:mm'), fim: fmt_(p.fim, 'HH:mm'), modo: p.modo, nomes: p.nomes, lugar: p.lugar, lat: p.loc.lat, lng: p.loc.lng }; })
  };
}

/** Quantos atendimentos há em cada um dos próximos dias (para a faixa de dias do painel). */
function adminSemana(chave, dataISO, n) {
  checarChave_(chave);
  const cfg = getConfig_();
  n = int_(n || 14, 1, 31);
  const ini = Utilities.parseDate(dataISO, TZ, 'yyyy-MM-dd');
  const fim = new Date(ini.getTime()); fim.setDate(fim.getDate() + n);
  const conta = {};
  calendario_(cfg).getEvents(ini, fim).forEach(function (e) {
    if (e.isAllDayEvent() || e.getTag('mona_modo') === 'bloqueio') return;
    const k = fmt_(e.getStartTime(), 'yyyy-MM-dd'); conta[k] = (conta[k] || 0) + 1;
  });
  const out = [];
  for (let i = 0; i < n; i++) { const d = new Date(ini.getTime()); d.setDate(d.getDate() + i); const k = fmt_(d, 'yyyy-MM-dd'); out.push({ data: k, n: conta[k] || 0 }); }
  return out;
}

/** Fecha um horário: ninguém consegue marcar nele. "O dia todo" = 00:00 a 23:59. */
function adminFechar(chave, dataISO, ini, fim, motivo) {
  checarChave_(chave);
  if (!/^\d\d:\d\d$/.test(ini) || !/^\d\d:\d\d$/.test(fim) || ini >= fim) erro_('Confira o horário: o início precisa ser antes do fim.');
  const cfg = getConfig_();
  const a = Utilities.parseDate(dataISO + ' ' + ini, TZ, 'yyyy-MM-dd HH:mm');
  const b = Utilities.parseDate(dataISO + ' ' + fim, TZ, 'yyyy-MM-dd HH:mm');
  const ev = calendario_(cfg).createEvent('⛔ ' + (String(motivo || '').trim().slice(0, 80) || 'Fechado'), a, b);
  ev.setTag('mona_modo', 'bloqueio');
  return { ok: true, id: ev.getId() };
}

/** Reabre um horário que ela tinha fechado. */
function adminReabrir(chave, id) {
  checarChave_(chave);
  const ev = calendario_(getConfig_()).getEventById(id);
  if (!ev || ev.getTag('mona_modo') !== 'bloqueio') erro_('Esse horário já está aberto.');
  ev.deleteEvent();
  return { ok: true };
}

/** Desmarca um atendimento e devolve o link para avisar o paciente no WhatsApp. */
function adminDesmarcar(chave, id) {
  checarChave_(chave);
  const ev = calendario_(getConfig_()).getEventById(id);
  if (!ev) erro_('Esse atendimento já foi desmarcado.');
  if (!MODOS[ev.getTag('mona_modo')]) erro_('Esse compromisso não foi marcado pelo link. Apague direto no Google Agenda.');
  const nome = String(ev.getTitle()).replace(/^(🏠|🏥)\s*/u, '').split(' ')[0];
  const ini = ev.getStartTime();
  let tel = String(ev.getTag('mona_tel') || '').replace(/\D/g, '');
  if (tel && tel.length <= 11) tel = '55' + tel;
  const quando = SEMANA_LONGA[ini.getDay()] + ', ' + fmt_(ini, 'dd/MM') + ' às ' + fmt_(ini, 'HH:mm');
  ev.deleteEvent();
  registrar_([new Date(), fmt_(ini, 'yyyy-MM-dd'), fmt_(ini, 'HH:mm'), 'DESMARCADO', nome, tel, '', '', '', '', id]);
  return {
    ok: true,
    whatsapp: tel ? 'https://wa.me/' + tel + '?text=' + encodeURIComponent('Oi, ' + nome + '! Aqui é a Monalisa. Precisei desmarcar nosso atendimento de ' + quando + '. Podemos marcar outro horário?') : ''
  };
}

/* ================= Utilitários ================= */

const SEMANA = ['dom', 'seg', 'ter', 'qua', 'qui', 'sex', 'sáb'];
const SEMANA_LONGA = ['domingo', 'segunda', 'terça', 'quarta', 'quinta', 'sexta', 'sábado'];
const MESES = ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez'];

function checarChave_(chave) {
  const k = chaveAdmin_();
  if (!k || chave !== k) throw new Error('Acesso negado.');
}
function hora_(dia, hhmm) { const p = hhmm.split(':'); const d = new Date(dia); d.setHours(+p[0], +p[1], 0, 0); return d; }
function fmt_(d, f) { return Utilities.formatDate(d, TZ, f); }
function norm_(s) { return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s+/g, ' ').trim(); }
function int_(v, min, max) { const n = Math.round(Number(v)); return isNaN(n) ? min : Math.max(min, Math.min(max, n)); }
function erro_(m) { throw new Error(m); }
