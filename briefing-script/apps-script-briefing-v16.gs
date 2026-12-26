/**
 * Briefing — Sites para Psicólogos
 * Recebe o envio do formulário de sites.jonasaraujo.com (POST JSON),
 * grava numa planilha, avisa o Jonas com uma ficha formatada e
 * responde à cliente na hora com o recebimento e os próximos passos.
 *
 * Planilha: "Briefings — Sites para Psicólogos" (criada na primeira execução)
 * E-mail ao Jonas: contatojonasaraujo@gmail.com, assunto
 * "Novo briefing — Sites para Psicólogos" (o mesmo de sempre, pra vigia
 * de briefings continuar encontrando).
 *
 * v15 (rodada v20 do Studio — pedidos automáticos): além de tudo
 * que a v14 fazia, cada briefing é ENCAMINHADO ao intermediário
 * do Studio (tipo 'receber-pedido'), que o guarda como pedido; o
 * Studio lista o pedido e o Jonas aprova (o site nasce como
 * rascunho) ou arquiva. O encaminhamento é o ÚLTIMO passo e vai
 * em try/catch próprio: se o intermediário estiver fora do ar ou
 * ainda não atualizado, o briefing segue gravado e avisado como
 * sempre — o pedido automático é acréscimo, nunca dependência.
 * A chave compartilhada (opcional) mora na propriedade de script
 * PEDIDOS_CHAVE DESTE projeto e precisa ser igual à do projeto
 * do intermediário, quando definida lá.
 *
 * v16 (programa "Ajuste tudo isso", 2026-12-26): correção na
 * resposta automática à cliente — a saudação usava só a PRIMEIRA
 * PALAVRA do nome (nome composto vinha cortado/errado); agora usa
 * o nome completo, exatamente como a pessoa escreveu no
 * formulário. Nada mais muda em relação à v15.
 */

var EMAIL_JONAS = 'contatojonasaraujo@gmail.com';
var NOME_PLANILHA = 'Briefings — Sites para Psicólogos';
var URL_INTERMEDIARIO_EDITOR = 'https://script.google.com/macros/s/AKfycbyZSY9BhYKeIOj-bz6k5ISWg0hJQfMnMuyefs8sBF-cKLkFgtKCvbTjFq4uJvEBIZAYVw/exec';

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.tryLock(10000);
  try {
    var d = JSON.parse(e.postData.contents);

    if (d.tipo === 'prova') {
      receberProva(d);
      return ContentService
        .createTextOutput(JSON.stringify({ ok: true }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    gravarNaPlanilha(d);
    avisarJonas(d);
    if (d.email) responderCliente(d);
    encaminharPedido(d);

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, erro: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function planilha() {
  var arquivos = DriveApp.getFilesByName(NOME_PLANILHA);
  var ss = arquivos.hasNext()
    ? SpreadsheetApp.open(arquivos.next())
    : SpreadsheetApp.create(NOME_PLANILHA);
  var aba = ss.getSheets()[0];
  aba.setName('Respostas');
  if (aba.getLastRow() === 0) {
    aba.appendRow(['Recebido em', 'Nome', 'E-mail', 'WhatsApp', 'CRP',
      'Modelo', 'Pacote', 'Adicionais', 'Valor da sessão', 'Duração', 'Pacotes de sessões',
      'Cidade', 'Modalidade', 'Abordagem', 'Públicos', 'Domínio', 'Domínio atual',
      'Opções de domínio', 'Verba Google (R$)',
      'Sobre', 'Sobre o atendimento', 'Observações', 'Escolhas na prévia',
      'Campanha no Google Ads', 'Foto (link)', 'Nome profissional']);
  }
  return aba;
}

function opcoesDominio(d) {
  var ops = [d.dominio_opcao1, d.dominio_opcao2, d.dominio_opcao3]
    .filter(function (v) { return v && String(v).trim(); })
    .map(function (v, i) { return (i + 1) + 'ª: ' + String(v).trim(); });
  return ops.join(' · ');
}

function gravarNaPlanilha(d) {
  planilha().appendRow([
    new Date(), d.nome || '', d.email || '', d.whatsapp || '', d.crp || '',
    d.modelo || '', d.pacote || '', d.adicionais || '', d.valor || '',
    d.duracao || '', d.pacotes || '', d.cidade || '', d.modalidade || '', d.abordagem || d.publico || '', d.publicos || '',
    d.dominio || '', d.dominio_atual || '', opcoesDominio(d),
    d.verba || '', d.sobre || '', d.sobre_atendimento || '',
    d.observacoes || '', d.escolhas_na_previa || '',
    d.campanha_google_ads || '', d.foto || '', d.nome_profissional || ''
  ]);
}

function linha(rotulo, valor) {
  if (!valor) return '';
  return '<tr><td style="padding:7px 12px 7px 0;color:#5c564d;font-size:13px;white-space:nowrap;vertical-align:top">' +
    rotulo + '</td><td style="padding:7px 0;color:#1c1a17;font-size:14px">' +
    String(valor).replace(/\n/g, '<br>') + '</td></tr>';
}

// ————————————————— Pedidos automáticos (v15/v20) —————————————————
// Encaminha o briefing ao intermediário do Studio como PEDIDO.
// Falha aqui NUNCA derruba o envio: planilha e e-mails já foram;
// o erro fica registrado no log do projeto e o briefing segue
// valendo pelos canais de sempre.
function encaminharPedido(d) {
  try {
    var props = PropertiesService.getScriptProperties();
    var payload = {
      tipo: 'receber-pedido',
      chavePedido: props.getProperty('PEDIDOS_CHAVE') || '',
      pedido: {
        respostas: d,
        escolhas: (d.escolhas && typeof d.escolhas === 'object') ? d.escolhas : null
      }
    };
    UrlFetchApp.fetch(URL_INTERMEDIARIO_EDITOR, {
      method: 'post',
      contentType: 'text/plain;charset=utf-8',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
  } catch (err) {
    console.log('encaminharPedido falhou (o briefing segue normal): ' + err);
  }
}

// As escolhas estruturadas da etapa 4, em texto corrido para a
// ficha do e-mail (o objeto em si viaja no pedido ao Studio).
function escolhasTexto(esc) {
  var NOMES_TIPO = { 1: 'Editorial', 2: 'Escuro e contido', 3: 'Claro e acolhedor', 4: 'Clássico e sóbrio', 5: 'Orgânico e fluido', 6: 'Urbano e direto', 7: 'Essencial', 8: 'Neutro' };
  var FORMAS = { arco: 'Arco', circular: 'Circular', reta: 'Retangular', arredondada: 'Arredondada' };
  var partes = [];
  if (esc.destaque) partes.push('Destaque ' + esc.destaque);
  if (esc.papel) partes.push('Fundo ' + esc.papel);
  if (esc.formaFoto) partes.push('Foto ' + (FORMAS[esc.formaFoto] || esc.formaFoto));
  if (esc.cantos) partes.push('Cantos ' + (esc.cantos === 'reto' ? 'retos' : 'arredondados'));
  if (esc.botaoFator) partes.push('Botão ' + (esc.botaoFator < 1 ? 'menor' : esc.botaoFator > 1 ? 'maior' : 'padrão'));
  if (esc.parTipografico) partes.push('Tipografia do ' + (NOMES_TIPO[esc.parTipografico] || esc.parTipografico));
  return partes.join(' · ');
}

function avisarJonas(d) {
  var html =
    '<link href="https://fonts.googleapis.com/css2?family=Bricolage+Grotesque:wght@500;700;800&family=DM+Sans:wght@400;500;700&display=swap" rel="stylesheet">' +
    '<div style="background:#faf7f2;padding:0;font-family:\'DM Sans\',Arial,Helvetica,sans-serif">' +
    '<div style="background:#ffffff;border-radius:20px;padding:32px">' +
    '<p style="margin:0 0 4px;color:#b4552d;font-size:12px;letter-spacing:2px;font-weight:bold">NOVO BRIEFING</p>' +
    '<h1 style="margin:0 0 4px;font-size:24px;color:#1c1a17;font-family:\'Bricolage Grotesque\',\'DM Sans\',Arial,sans-serif">' + (d.nome || 'Sem nome') + '</h1>' +
    '<p style="margin:0 0 18px;color:#5c564d;font-size:14px">' +
      (d.modelo || '') + ' · ' + (d.pacote || '') + '</p>' +
    '<table style="border-collapse:collapse;width:100%">' +
      linha('WhatsApp', d.whatsapp) +
      linha('E-mail', d.email) +
      linha('Nome profissional', d.nome_profissional) +
      linha('Foto profissional', d.foto) +
      linha('CRP', d.crp) +
      linha('Adicionais', d.adicionais) +
      linha('Valor da sessão', d.valor ? 'R$ ' + d.valor : '') +
      linha('Duração', d.duracao) +
      linha('Pacotes de sessões', d.pacotes) +
      linha('Modalidade', d.modalidade) +
      linha('Cidade', d.cidade) +
      linha('Abordagem', d.abordagem || d.publico) +
      linha('Públicos', d.publicos) +
      linha('Domínio', d.dominio) +
      linha('Domínio atual', d.dominio_atual) +
      linha('Opções de domínio', opcoesDominio(d)) +
      linha('Campanha', d.campanha_google_ads) +
      linha('Verba Google', d.verba ? 'R$ ' + d.verba + '/mês' : '') +
      linha('Escolhas na prévia', d.escolhas_na_previa) +
      (d.escolhas ? linha('Escolhas do visual (etapa 4)', escolhasTexto(d.escolhas)) : '') +
      linha('Sobre', d.sobre) +
      linha('Sobre o atendimento', d.sobre_atendimento) +
      linha('Observações', d.observacoes) +
    '</table>' +
    '<p style="margin:20px 0 0;color:#5c564d;font-size:12px">Respostas completas também na planilha “' +
      NOME_PLANILHA + '”.</p>' +
    '</div></div>';

  MailApp.sendEmail({
    to: EMAIL_JONAS,
    subject: 'Novo briefing — Sites para Psicólogos',
    body: 'Novo briefing de ' + (d.nome || '') + ' (' + (d.modelo || '') +
      ', ' + (d.pacote || '') + '). Abra a versão formatada ou a planilha ' +
      NOME_PLANILHA + '.',
    htmlBody: html
  });
}

function responderCliente(d) {
  var nomeCompleto = d.nome || '';
  var html =
    '<link href="https://fonts.googleapis.com/css2?family=Bricolage+Grotesque:wght@500;700;800&family=DM+Sans:wght@400;500;700&display=swap" rel="stylesheet">' +
    '<div style="background:#faf7f2;padding:0;font-family:\'DM Sans\',Arial,Helvetica,sans-serif">' +
    '<div style="background:#ffffff;border-radius:20px;padding:32px">' +
    '<p style="margin:0 0 4px;color:#b4552d;font-size:12px;letter-spacing:2px;font-weight:bold">SITES PARA PSICÓLOGOS</p>' +
    '<h1 style="margin:0 0 14px;font-size:24px;color:#1c1a17;font-family:\'Bricolage Grotesque\',\'DM Sans\',Arial,sans-serif">Recebi o seu pedido' +
      (nomeCompleto ? ', ' + nomeCompleto : '') + '.</h1>' +
    '<p style="margin:0 0 12px;color:#1c1a17;font-size:15px;line-height:1.55">Obrigado pelo envio. ' +
    'Ele chegou completo, com as suas escolhas:</p>' +
    '<table style="border-collapse:collapse;width:100%">' +
      linha('Modelo', d.modelo) +
      linha('Pacote', d.pacote) +
      linha('Adicionais', d.adicionais) +
    '</table>' +
    '<p style="margin:16px 0 8px;color:#1c1a17;font-size:15px;line-height:1.55"><strong>Como funciona a partir daqui:</strong></p>' +
    '<p style="margin:0 0 6px;color:#1c1a17;font-size:15px;line-height:1.55">1. Em até 1 dia útil, eu respondo pessoalmente com o resumo do projeto e o <strong>contrato para a sua assinatura</strong>.</p>' +
    '<p style="margin:0 0 6px;color:#1c1a17;font-size:15px;line-height:1.55">2. Assinado o contrato, eu te mando o <strong>Pix ou o link de pagamento da entrada de 50%</strong>. É o seu pagamento que confirma o início da produção.</p>' +
    '<p style="margin:0 0 6px;color:#1c1a17;font-size:15px;line-height:1.55">3. O domínio é registrado <strong>no seu nome</strong>, e a produção leva de 7 a 10 dias úteis, contados do pedido completo e da entrada confirmada. Você recebe a <strong>prévia no seu próprio domínio</strong>: ela abre só pra você, ainda fora do Google, pra você ver tudo com calma.</p>' +
    '<p style="margin:0 0 6px;color:#1c1a17;font-size:15px;line-height:1.55">4. Na prévia, você reúne <strong>todos os ajustes numa mensagem só</strong> e eu aplico. Aprovada a prévia, você paga os <strong>50% finais</strong> e a página é publicada — igual à que você aprovou.</p>' +
    '<p style="margin:16px 0 0;color:#5c564d;font-size:14px;line-height:1.55">Se quiser adiantar alguma dúvida, é só responder a este e-mail.</p>' +
    '<p style="margin:18px 0 0;color:#1c1a17;font-size:15px">Jonas Araújo<br>' +
    '<span style="color:#5c564d;font-size:13px">Criação de sites para psicólogos · sites.jonasaraujo.com</span></p>' +
    '</div></div>';

  MailApp.sendEmail({
    to: d.email,
    replyTo: EMAIL_JONAS,
    name: 'Jonas Araújo',
    subject: 'Recebi o seu pedido — Sites para Psicólogos',
    body: 'Recebi o seu pedido, ' + nomeCompleto + '. Em até 1 dia útil eu ' +
      'respondo pessoalmente com o resumo do projeto e o contrato para a sua ' +
      'assinatura. Assinado, eu te mando o Pix ou o link da entrada de 50%; ' +
      'com o pagamento, a produção começa. — Jonas Araújo',
    htmlBody: html
  });
}

/**
 * Prova de ajustes (tipo: 'prova') — a cliente devolve a prova pelo link
 * dela; o Jonas recebe a ficha com o que foi aprovado e os ajustes
 * pedidos, item por item. Assunto: "Prova de ajustes — <nome>".
 */
function receberProva(d) {
  // Prova do próprio Jonas (semEmail): sem e-mail — a devolução é
  // registrada na aba Devoluções e os ajustes são aplicados direto.
  if (d.semEmail) { registrarDevolucao(d); return; }
  var itens = d.itens || [];
  var ajustes = itens.filter(function (i) { return i.estado === 'ajustar'; });
  var certos = itens.filter(function (i) { return i.estado !== 'ajustar'; });
  var anexos = [];
  itens.forEach(function (i) {
    (i.arquivos || []).forEach(function (a) {
      try {
        anexos.push(Utilities.newBlob(
          Utilities.base64Decode(a.base64),
          a.mime || 'image/jpeg',
          (d.cliente || 'cliente') + ' — ' + i.item + ' — ' + (a.nome || 'foto.jpg')));
      } catch (e) {}
    });
  });

  function bloco(titulo, lista, comNota) {
    if (!lista.length) return '';
    var h = '<p style="margin:18px 0 8px;font-family:\'Bricolage Grotesque\',Arial,sans-serif;font-weight:700;font-size:16px;color:#1c1a17">' + titulo + '</p>';
    lista.forEach(function (i) {
      h += '<p style="margin:0 0 4px;color:#1c1a17;font-size:14px;line-height:1.5"><strong>' +
        (i.secao ? i.secao + ' · ' : '') + i.item + '</strong></p>';
      if (comNota && i.nota) {
        h += '<p style="margin:0 0 10px;color:#b4552d;font-size:14px;line-height:1.5">Ajuste: ' +
          String(i.nota).replace(/\n/g, '<br>') + '</p>';
      } else if (comNota && i.arquivos && i.arquivos.length) {
        h += '<p style="margin:0 0 10px;color:#b4552d;font-size:14px;line-height:1.5">Arquivo novo anexado a este e-mail.</p>';
      } else {
        h += '<p style="margin:0 0 10px"></p>';
      }
    });
    return h;
  }

  var resumo = ajustes.length === 0
    ? 'A cliente aprovou todos os ' + itens.length + ' itens. Pode cobrar os 50% finais e publicar.'
    : 'A cliente aprovou ' + certos.length + ' itens e pediu ' + ajustes.length +
      (ajustes.length === 1 ? ' ajuste.' : ' ajustes.');

  var html =
    '<link href="https://fonts.googleapis.com/css2?family=Bricolage+Grotesque:wght@500;700;800&family=DM+Sans:wght@400;500;700&display=swap" rel="stylesheet">' +
    '<div style="background:#faf7f2;padding:0;font-family:\'DM Sans\',Arial,Helvetica,sans-serif">' +
    '<div style="background:#ffffff;border-radius:20px;padding:32px">' +
    '<p style="margin:0 0 6px;color:#b4552d;font-size:12px;font-weight:700;letter-spacing:2px">SITES PARA PSICÓLOGOS</p>' +
    '<p style="margin:0 0 6px;font-family:\'Bricolage Grotesque\',Arial,sans-serif;font-weight:800;font-size:24px;color:#1c1a17">Prova devolvida — ' + (d.cliente || '') + '</p>' +
    '<p style="margin:0 0 6px;color:#5c564d;font-size:14px;line-height:1.55">Prévia em ' + (d.dominio || '') + ' · ' + resumo + '</p>' +
    bloco('Ajustes pedidos', ajustes, true) +
    bloco('Itens aprovados', certos, false) +
    (d.extra ? '<p style="margin:14px 0 0;color:#1c1a17;font-size:14px;line-height:1.55"><strong>Ela também escreveu:</strong> ' + String(d.extra).replace(/\n/g, '<br>') + '</p>' : '') +
    '<p style="margin:18px 0 0;color:#5c564d;font-size:13px">Enviado pela página de prova da cliente.</p>' +
    '</div></div>';

  var texto = 'Prova devolvida — ' + (d.cliente || '') + '\nPrévia em ' + (d.dominio || '') + '\n' + resumo + '\n\n' +
    ajustes.map(function (i) { return 'AJUSTAR · ' + (i.secao ? i.secao + ' · ' : '') + i.item + (i.nota ? '\n  ' + i.nota : ''); }).join('\n') +
    '\n\nAprovados:\n' +
    certos.map(function (i) { return 'OK · ' + (i.secao ? i.secao + ' · ' : '') + i.item; }).join('\n');

  MailApp.sendEmail({
    to: EMAIL_JONAS,
    subject: 'Prova de ajustes — ' + (d.cliente || ''),
    body: texto,
    htmlBody: html,
    name: 'Sites para Psicólogos',
    attachments: anexos
  });

  // Link permanente (decisão do Jonas, 2026-12-24): a devolução NÃO
  // desativa mais o código — a cliente reusa o mesmo link nas próximas
  // provas. Desativar é manual, na planilha, quando ele quiser.
  if (d.email) copiarProvaCliente(d, ajustes, certos);
}

/**
 * Página única da prova (v11): a página sites.jonasaraujo.com/prova busca
 * os itens da cliente pelo código do link (?p=codigo) via JSONP.
 * Os dados ficam na aba "Provas" da planilha: Código | Ativa | Dados (JSON).
 */
function abaProvas() {
  var ss = planilha().getParent();
  var aba = ss.getSheetByName('Provas');
  if (!aba) {
    aba = ss.insertSheet('Provas');
    aba.appendRow(['Código', 'Ativa', 'Dados (JSON)']);
  }
  return aba;
}

function doGet(e) {
  var codigo = (e.parameter.prova || '').toString().trim();
  var cb = (e.parameter.callback || '').toString();
  var saida = { erro: 'nao-encontrada' };
  if (codigo) {
    var aba = abaProvas();
    var dados = aba.getDataRange().getValues();
    for (var i = 1; i < dados.length; i++) {
      if (String(dados[i][0]).trim() === codigo) {
        if (String(dados[i][1]).trim().toLowerCase() === 'sim') {
          try { saida = { dados: JSON.parse(dados[i][2]) }; } catch (err) {}
        } else {
          saida = { erro: 'encerrada' };
        }
        break;
      }
    }
  }
  if (saida.dados) {
    try {
      var dv = abaDevolucoes().getDataRange().getValues();
      for (var j = dv.length - 1; j >= 1; j--) {
        if (String(dv[j][0]).trim() === codigo) { var vu = dv[j][1]; saida.ultima = (vu instanceof Date) ? Utilities.formatDate(vu, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm') : String(vu); break; }
      }
    } catch (err) {}
  }
  if (cb) {
    return ContentService
      .createTextOutput(cb + '(' + JSON.stringify(saida) + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(JSON.stringify(saida))
    .setMimeType(ContentService.MimeType.JSON);
}

function desativarProva(codigo) {
  if (!codigo) return;
  var aba = abaProvas();
  var dados = aba.getDataRange().getValues();
  for (var i = 1; i < dados.length; i++) {
    if (String(dados[i][0]).trim() === String(codigo).trim()) {
      aba.getRange(i + 1, 2).setValue('não');
      return;
    }
  }
}

/**
 * Cópia da prova devolvida, pra cliente (autorizada pelo Jonas em
 * 2026-12-23): o registro dela do que aprovou e do que pediu.
 */
function copiarProvaCliente(d, ajustes, certos) {
  var linhas = ajustes.map(function (i) {
    return '<p style="margin:0 0 6px;color:#1c1a17;font-size:14px;line-height:1.5">· <strong>' +
      i.item + '</strong>' + (i.nota ? ' — ' + String(i.nota).replace(/\n/g, '<br>') : '') + '</p>';
  }).join('');
  var resumo = ajustes.length === 0
    ? 'Você aprovou todos os itens da prova. Agora eu te mando o link dos 50% finais — confirmado o pagamento, a página é publicada, igual à que você aprovou.'
    : 'Você aprovou ' + certos.length + (certos.length === 1 ? ' item' : ' itens') + ' e pediu ' +
      ajustes.length + (ajustes.length === 1 ? ' ajuste' : ' ajustes') +
      '. Eu aplico os ajustes e te mostro a prévia de novo, pra sua aprovação fechar a etapa.';
  var html =
    '<link href="https://fonts.googleapis.com/css2?family=Bricolage+Grotesque:wght@500;700;800&family=DM+Sans:wght@400;500;700&display=swap" rel="stylesheet">' +
    '<div style="background:#faf7f2;padding:0;font-family:\'DM Sans\',Arial,Helvetica,sans-serif">' +
    '<div style="background:#ffffff;border-radius:20px;padding:32px">' +
    '<p style="margin:0 0 6px;color:#b4552d;font-size:12px;font-weight:700;letter-spacing:2px">SITES PARA PSICÓLOGOS</p>' +
    '<p style="margin:0 0 6px;font-family:\'Bricolage Grotesque\',Arial,sans-serif;font-weight:800;font-size:24px;color:#1c1a17">A sua prova foi enviada</p>' +
    '<p style="margin:0 0 6px;color:#5c564d;font-size:14px;line-height:1.55">Oi, ' + (d.cliente || '') + '. Esta é a cópia da prova que você acabou de devolver, pra ficar com o registro.</p>' +
    '<p style="margin:12px 0 0;color:#1c1a17;font-size:14px;line-height:1.55">' + resumo + '</p>' +
    (ajustes.length ? '<p style="margin:16px 0 8px;font-weight:700;font-size:15px;color:#1c1a17">Ajustes que você pediu</p>' + linhas : '') +
    '<p style="margin:18px 0 0;color:#5c564d;font-size:13px">Qualquer dúvida, é só responder este e-mail ou me chamar no WhatsApp.<br>Jonas Araújo · <a href="https://sites.jonasaraujo.com" style="color:#b4552d;text-decoration:none">sites.jonasaraujo.com</a></p>' +
    '</div></div>';
  var texto = 'A sua prova foi enviada\n\n' + resumo + '\n' +
    (ajustes.length
      ? '\nAjustes que você pediu:\n' + ajustes.map(function (i) { return '- ' + i.item + (i.nota ? ': ' + i.nota : ''); }).join('\n')
      : '');
  MailApp.sendEmail({
    to: d.email,
    subject: 'Cópia da sua prova de ajustes — Sites para Psicólogos',
    body: texto,
    htmlBody: html,
    name: 'Jonas Araújo',
    replyTo: EMAIL_JONAS
  });
}

/**
 * Devoluções sem e-mail (v12): provas marcadas com semEmail (a do
 * próprio Jonas) são registradas na aba "Devoluções" da planilha —
 * Código | Recebido em | Dados (JSON) | Processada — pra vigia
 * aplicar os ajustes automaticamente.
 */
function abaDevolucoes() {
  var ss = planilha().getParent();
  var aba = ss.getSheetByName('Devoluções');
  if (!aba) {
    aba = ss.insertSheet('Devoluções');
    aba.appendRow(['Código', 'Recebido em', 'Dados (JSON)', 'Processada']);
  }
  return aba;
}

function registrarDevolucao(d) {
  abaDevolucoes().appendRow([
    d.codigo || '',
    Utilities.formatDate(new Date(), 'America/Recife', 'dd/MM/yyyy HH:mm'),
    JSON.stringify(d),
    ''
  ]);
}
