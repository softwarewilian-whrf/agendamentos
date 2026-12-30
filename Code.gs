// Gera horários de 30 em 30 min; o último começa 30 min antes de fechar
function faixa(abre, fecha) {
  const lista = [];
  for (let m = abre * 60; m < fecha * 60; m += 30) {
    lista.push(('0' + Math.floor(m / 60)).slice(-2) + ':' + ('0' + (m % 60)).slice(-2));
  }
  return lista;
}

// ====== AJUSTE AQUI ======
const CFG = {
  salao: 'Assis Universe by Wilian',
  profissionais: [
    'Ana',
    'Bruno',
    'Carla',
    'Diego',
    'Eduarda',
    'Felipe',
    'Gabriela',
    'Henrique',
    'Isabela',
    'João'
  ],
  horariosSemana: faixa(9, 21),   // segunda a sexta
  horariosSabado: faixa(8, 18),
  diasFechados: [0],             // 0 = domingo
  folgas: [],                    // ex.: ['2027-01-01']
  diasAFrente: 60
};
const FUSO = 'America/Sao_Paulo';
const ABA = 'Agendamentos';

function configurar() {
  const ss = SpreadsheetApp.getActive();
  const s = ss.getSheetByName(ABA) || ss.insertSheet(ABA);
  s.getRange('A:I').setNumberFormat('@');
  s.getRange('A1:I1').setValues([['Código', 'Data', 'Hora', 'Profissional', 'Nome', 'Sobrenome', 'WhatsApp', 'Status', 'Atualizado em']]);
  s.setFrozenRows(1);
}

const aba = () => {
  const s = SpreadsheetApp.getActive().getSheetByName(ABA);
  if (!s) throw new Error('Aba Agendamentos não encontrada. Execute configurar().');
  return s;
};
const linhas = () => aba().getDataRange().getDisplayValues().slice(1);
const agora = () => Utilities.formatDate(new Date(), FUSO, 'yyyy-MM-dd HH:mm');
const json = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

const normZap = v => {
  const digitos = String(v || '').replace(/\D/g, '').replace(/^55(?=\d{10,11}$)/, '');
  return digitos.length >= 10 ? digitos.slice(-11) : digitos;
};

function doGet() {
  try {
    const ocupados = linhas()
      .filter(l => String(l[7] || '').trim() === 'Ativo')
      .map(l => [l[1], l[2], l[3]]);
    return json({ cfg: CFG, agora: agora(), ocupados });
  } catch (err) {
    return json({ ok: false, erro: err.message });
  }
}

function doPost(e) {
  const trava = LockService.getScriptLock();
  try {
    trava.waitLock(20000);
    const r = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const zap = String(r.whatsapp || '').replace(/\D/g, '');

    if (r.acao === 'agendar') {
      const nome = limpar(r.nome);
      const sobrenome = limpar(r.sobrenome);
      if (!nome || !sobrenome || zap.length < 10 || zap.length > 13) {
        throw new Error('Preencha nome, sobrenome e WhatsApp com DDD.');
      }
      validar(r);
      const codigo = Utilities.getUuid().slice(0, 6).toUpperCase();
      aba().appendRow([codigo, r.data, r.hora, r.prof, nome, sobrenome, zap, 'Ativo', agora()]);
      SpreadsheetApp.flush();
      return json({ ok: true, codigo });
    }

    if (!['consultar', 'cancelar', 'alterar'].includes(r.acao)) {
      throw new Error('Ação inválida.');
    }

    const todas = linhas();
    const cod = String(r.codigo || '').trim().toUpperCase();
    const agoraStr = agora();
    const zapAlvo = normZap(zap);

    const i = todas.findIndex(
      l =>
        String(l[0] || '').trim().toUpperCase() === cod &&
        normZap(l[6]) === zapAlvo &&
        String(l[7] || '').trim() === 'Ativo'
    );
    if (i < 0) throw new Error('Agendamento não encontrado. Confira o código e o WhatsApp.');

    const n = i + 2;
    let reserva = { data: todas[i][1], hora: todas[i][2], prof: todas[i][3] };

    if (r.acao === 'cancelar') {
      aba().getRange(n, 8, 1, 2).setValues([['Cancelado', agoraStr]]);
      SpreadsheetApp.flush();
      return json({ ok: true, cancelado: true, reserva });
    }

    if (`${todas[i][1]} ${todas[i][2]}` <= agoraStr) {
      throw new Error('Não é possível alterar um horário que já passou.');
    }

    if (r.acao === 'alterar') {
      validar(r);
      aba().getRange(n, 2, 1, 3).setValues([[r.data, r.hora, r.prof]]);
      aba().getRange(n, 9).setValue(agoraStr);
      reserva = { data: r.data, hora: r.hora, prof: r.prof };
    }

    SpreadsheetApp.flush();
    return json({ ok: true, reserva });
  } catch (err) {
    return json({ ok: false, erro: err.message });
  } finally {
    trava.releaseLock();
  }
}

const limpar = t => String(t || '').trim().replace(/^[=+\-@]+/, '').slice(0, 40);

function validar(r) {
  const d = new Date(`${r.data}T12:00:00Z`);
  const agoraStr = agora();
  const limite = Utilities.formatDate(new Date(Date.now() + CFG.diasAFrente * 864e5), FUSO, 'yyyy-MM-dd');
  const grade = d.getUTCDay() === 6 ? CFG.horariosSabado : CFG.horariosSemana;

  if (
    !/^\d{4}-\d{2}-\d{2}$/.test(r.data) ||
    isNaN(d) ||
    !grade.includes(r.hora) ||
    !CFG.profissionais.includes(r.prof) ||
    CFG.diasFechados.includes(d.getUTCDay()) ||
    CFG.folgas.includes(r.data) ||
    r.data > limite ||
    `${r.data} ${r.hora}` <= agoraStr
  ) {
    throw new Error('Data ou horário indisponível.');
  }

  if (linhas().some(l => String(l[7] || '').trim() === 'Ativo' && l[1] === r.data && l[2] === r.hora && l[3] === r.prof)) {
    throw new Error('Esse horário acabou de ser reservado. Escolha outro.');
  }
}