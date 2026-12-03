/* >>> LIMITE DE INATIVIDADE (copia de PAINEIS\_COMUM\inatividade.js) >>> */
/* ==========================================================================
   LIMITE DE INATIVIDADE dos paineis (23/09/2026 -- pedido: 1 hora)
   --------------------------------------------------------------------------
   Conta o tempo SEM MEXER (mouse, teclado, rolagem, toque) com o painel
   aberto e logado. A tela de senha nao conta. Ao chegar no limite:
     1. aviso por cima de tudo, com 60 s para continuar;
     2. passado o prazo, GRAVA o que estiver pendente (gancho do painel);
     3. so com a gravacao CONFIRMADA encerra a sessao DESTA aba
        (signOut scope 'local' -- as outras abas e paineis nao caem) e
        recarrega, voltando a tela de senha.
   Se a gravacao falhar, NAO sai: cobre a tela, avisa e tenta de novo a cada
   minuto. Nada digitado se perde por causa do limite.
   Computador que dormiu alem do prazo: ao acordar ja vai para o passo 2.

   Uso (uma vez, depois de o painel ter o cliente Supabase):
     LimiteInatividade.iniciar({
       logado: function () { return true/false },   // painel aberto e logado
       gravar: async function () { return true },   // true SO se tudo gravado
       sair:   async function () { ... }            // opcional (padrao: signOut local)
     });
   Copia mestre: PAINEIS\_COMUM\inatividade.js -- cada painel leva uma copia.
   ========================================================================== */
(function () {
  'use strict';
  if (window.LimiteInatividade) return;

  var cfg = null;
  var ultimo = Date.now();
  var fase = 'livre';           // livre | aviso | gravando | falhou
  var caixa = null, tique = null, retentar = null;
  var FLAG = 'limite_inatividade_saiu';
  var EVENTOS = ['mousemove', 'mousedown', 'pointerdown', 'keydown', 'wheel', 'touchstart', 'input', 'scroll'];
  var FONTE = 'Calibri,Carlito,"Segoe UI",Arial,sans-serif';
  var BT1 = 'background:linear-gradient(135deg,#D5DF66,#C0D15E);color:#1B302F;border:0;border-radius:8px;' +
            'padding:11px 14px;font:700 15px ' + FONTE + ';cursor:pointer';
  var BT2 = 'background:transparent;color:#A9BDB9;border:1px solid #3A5654;border-radius:8px;' +
            'padding:9px 14px;font:600 14px ' + FONTE + ';cursor:pointer';

  function tempoTxt() {
    var m = cfg.minutos;
    if (m % 60 === 0) return (m / 60) + (m === 60 ? ' hora' : ' horas');
    return m + ' minutos';
  }
  function logado() {
    try { return !!(cfg && cfg.logado && cfg.logado()); } catch (e) { return false; }
  }
  function limiteMs() { return cfg.minutos * 60000; }
  function avisoMs() { return cfg.avisoSegundos * 1000; }
  function espera(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }
  function comPrazo(p, ms) {
    return new Promise(function (res, rej) {
      var t = setTimeout(function () { rej(new Error('sem resposta em ' + Math.round(ms / 1000) + ' s')); }, ms);
      Promise.resolve(p).then(function (v) { clearTimeout(t); res(v); },
                              function (e) { clearTimeout(t); rej(e); });
    });
  }

  // ---------- atividade ----------
  function mexeu(ev) {
    if (!cfg) return;
    if (fase === 'livre') { ultimo = Date.now(); return; }
    // No aviso so clique/tecla contam (mouse esbarrado nao). Dentro da caixa
    // quem decide sao os botoes.
    if (fase === 'aviso' && ev && /^(keydown|mousedown|pointerdown|touchstart)$/.test(ev.type)) {
      if (caixa && ev.target && caixa.contains(ev.target) && ev.target.tagName === 'BUTTON') return;
      continuar();
    }
  }

  // ---------- caixa (modelo da tela de entrada) ----------
  function fecharCaixa() {
    clearInterval(tique); tique = null;
    if (caixa && caixa.parentNode) caixa.parentNode.removeChild(caixa);
    caixa = null;
  }
  // Tudo montado por elemento e estilo por style.cssText: os paineis de porta
  // tem CSP style-src 'self', que BLOQUEIA atributo de estilo escrito dentro de
  // HTML (mas deixa passar o estilo posto por JavaScript). partes = lista de
  // textos, {br:1} ou {texto, css, id}.
  function el(tag, css, texto) {
    var e = document.createElement(tag);
    if (css) e.style.cssText = css;
    if (texto != null) e.textContent = texto;
    return e;
  }
  function montarCaixa(titulo, partes, botoes) {
    fecharCaixa();
    caixa = el('div', 'position:fixed;top:0;left:0;right:0;bottom:0;z-index:2147483647;' +
      'background:#1B302F;display:flex;align-items:center;justify-content:center;font-family:' + FONTE);
    caixa.id = 'limite-inatividade';
    caixa.setAttribute('role', 'alertdialog');
    var box = el('div', 'background:#24403E;border:1px solid #3A5654;border-radius:14px;padding:28px;' +
      'width:min(92vw,400px);box-shadow:0 18px 50px rgba(0,0,0,.45);text-align:center;color:#F2F5F1;' +
      'display:flex;flex-direction:column;gap:12px;box-sizing:border-box');
    box.appendChild(el('div', 'font:700 19px ' + FONTE + ';color:#F2F5F1', titulo));
    var txt = el('div', 'font:14px/1.45 ' + FONTE + ';color:#A9BDB9');
    (partes || []).forEach(function (p) {
      if (typeof p === 'string') { txt.appendChild(document.createTextNode(p)); return; }
      if (p.br) { txt.appendChild(document.createElement('br')); return; }
      var s = el(p.tag || 'span', p.css || '', p.texto);
      if (p.id) s.id = p.id;
      txt.appendChild(s);
    });
    box.appendChild(txt);
    (botoes || []).forEach(function (b) {
      var bt = document.createElement('button');
      bt.type = 'button';
      bt.style.cssText = b.principal ? BT1 : BT2;
      bt.textContent = b.rotulo;
      bt.onclick = b.acao;
      box.appendChild(bt);
    });
    caixa.appendChild(box);
    (document.body || document.documentElement).appendChild(caixa);
    var p = box.querySelector('button');
    if (p) try { p.focus(); } catch (e) {}
  }

  function abrirAviso() {
    fase = 'aviso';
    montarCaixa('Você ainda está aí?',
      ['O painel está há ' + tempoTxt() + ' sem uso. Por segurança ele vai sair em ',
       { tag: 'b', id: 'limite-inatividade-seg', css: 'color:#D5DF66', texto: String(cfg.avisoSegundos) },
       ' s.', { br: 1 }, 'O que foi alterado é gravado antes de sair.'],
      [{ rotulo: 'Continuar no painel', principal: true, acao: continuar },
       { rotulo: 'Sair agora', acao: function () { void sair(); } }]);
    tique = setInterval(verificar, 1000);
  }
  function continuar() {
    clearTimeout(retentar);
    ultimo = Date.now();
    fase = 'livre';
    fecharCaixa();
  }
  function falhou(motivo) {
    fase = 'falhou';
    var partes = ['Não consegui confirmar a gravação das últimas alterações, então o painel continua aberto ' +
      'para não perder nada. Tento de novo a cada minuto.'];
    if (motivo) partes.push({ br: 1 }, { css: 'font-size:12px;color:#F4B6B6', texto: String(motivo) });
    montarCaixa('O painel não saiu', partes,
      [{ rotulo: 'Voltar ao painel', principal: true, acao: continuar },
       { rotulo: 'Tentar de novo', acao: function () { void sair(); } }]);
    clearTimeout(retentar);
    retentar = setTimeout(function () { if (fase === 'falhou') void sair(); }, cfg.retentarMs);
  }

  // ---------- relogio ----------
  function verificar() {
    if (!cfg) return;
    if (!logado()) {                      // tela de senha: nao conta
      ultimo = Date.now();
      if (fase === 'aviso') { fase = 'livre'; fecharCaixa(); }
      return;
    }
    if (fase !== 'livre' && fase !== 'aviso') return;
    var parado = Date.now() - ultimo;
    if (parado >= limiteMs() + avisoMs()) { void sair(); return; }
    if (parado >= limiteMs()) {
      if (fase !== 'aviso') abrirAviso();
      var s = document.getElementById('limite-inatividade-seg');
      if (s) s.textContent = String(Math.max(0, Math.ceil((limiteMs() + avisoMs() - parado) / 1000)));
    }
  }

  // ---------- saida ----------
  async function sairPadrao() {
    var sb = (cfg.cliente && cfg.cliente()) || window.__SB_PAINEL__;
    if (sb && sb.auth && sb.auth.signOut) await sb.auth.signOut({ scope: 'local' });
  }
  async function sair() {
    if (fase === 'gravando') return;
    clearTimeout(retentar);
    fase = 'gravando';
    montarCaixa('Saindo por inatividade', ['Gravando o que estava pendente…'], []);
    // Campo com texto ainda nao confirmado: o blur dispara o onchange dele.
    try {
      var a = document.activeElement;
      if (a && a !== document.body && typeof a.blur === 'function') a.blur();
    } catch (e) {}
    await espera(400);
    var ok = false, erro = '';
    try { ok = await comPrazo(cfg.gravar(), cfg.prazoGravarMs); }
    catch (e) { erro = (e && e.message) || String(e); ok = false; }
    if (ok !== true) { falhou(erro); return; }
    try { sessionStorage.setItem(FLAG, String(Date.now())); } catch (e) {}
    window.__SAINDO_INATIVIDADE__ = true;   // o beforeunload do painel deixa passar
    try { await comPrazo(cfg.sair ? cfg.sair() : sairPadrao(), 10000); } catch (e) {}
    location.reload();
  }

  // ---------- recado depois de sair ----------
  function recadoDepoisDeSair() {
    var t = 0;
    try { t = +sessionStorage.getItem(FLAG) || 0; sessionStorage.removeItem(FLAG); } catch (e) {}
    if (!t || Date.now() - t > 300000) return;
    var d = document.createElement('div');
    d.style.cssText = 'position:fixed;top:14px;left:50%;transform:translateX(-50%);z-index:2147483647;' +
      'background:#24403E;color:#F2F5F1;border:1px solid #D5DF66;border-radius:10px;padding:10px 16px;' +
      'font:600 14px ' + FONTE + ';box-shadow:0 8px 24px rgba(0,0,0,.35);max-width:92vw;text-align:center;cursor:pointer';
    d.textContent = 'O painel saiu depois de ' + tempoTxt() + ' sem uso. Tudo foi gravado. Entre de novo.';
    d.onclick = function () { d.remove(); };
    document.body.appendChild(d);
    setTimeout(function () { if (d.parentNode) d.remove(); }, 12000);
  }

  function iniciar(o) {
    if (cfg) return;
    cfg = { minutos: 60, avisoSegundos: 60, prazoGravarMs: 90000, retentarMs: 60000 };
    for (var k in o) if (Object.prototype.hasOwnProperty.call(o, k)) cfg[k] = o[k];
    ultimo = Date.now();
    EVENTOS.forEach(function (n) { window.addEventListener(n, mexeu, { capture: true, passive: true }); });
    document.addEventListener('visibilitychange', verificar);
    window.addEventListener('focus', verificar);
    window.addEventListener('pageshow', verificar);
    setInterval(verificar, 5000);
    if (document.body) recadoDepoisDeSair();
    else document.addEventListener('DOMContentLoaded', recadoDepoisDeSair, { once: true });
  }

  window.LimiteInatividade = {
    iniciar: iniciar,
    estado: function () {
      return { fase: fase, paradoSeg: Math.round((Date.now() - ultimo) / 1000), logado: logado(),
               minutos: cfg && cfg.minutos };
    },
    // Teste: finge que ficou parado ms a mais (so afeta esta aba).
    _recuar: function (ms) { ultimo -= ms; verificar(); }
  };
})();
/* <<< LIMITE DE INATIVIDADE */
/* Camada de login do painel ANALISE BOLETOS.
 *
 * O index.html publicado nasce SEM dados -- o Pages serve o site publicamente
 * mesmo com o repositorio privado. A carteira mora no Postgres, atras de RLS,
 * e so desce depois do login.
 *
 * Regras herdadas dos outros paineis:
 *  - persistSession:false. A sessao vive so na memoria da aba; em maquina
 *    compartilhada, a proxima pessoa nao entra ja logada.
 *  - link de recuperacao NAO vale como sessao: quem tem acesso ao e-mail
 *    entraria sem saber a senha.
 *  - nada de polling curto em getSession() -- o supabase-js serializa a
 *    chamada num lock e a aba congela.
 */
(function () {
  "use strict";

  var SUPABASE_URL = "https://pyrniqluywejmgzqkari.supabase.co";
  var SUPABASE_KEY = "sb_publishable_fXWQGDirOvs5xfxZDaSOtg_Jgd7vcbu";
  var LIB = "https://cdn.jsdelivr.net/npm/@supabase/supabase-js@2.45.4/dist/umd/supabase.js";

  var sb = null;
  var resolver, rejeitar;
  var entregue = false;   // a carteira ja foi entregue ao painel uma vez?
  // O painel espera esta promessa; ela so resolve depois do login.
  window.__DADOS_BOLETOS__ = new Promise(function (res, rej) { resolver = res; rejeitar = rej; });

  /* ---------------- tela de login ---------------- */
  function el(tag, css, html) {
    var e = document.createElement(tag);
    if (css) e.style.cssText = css;
    if (html != null) e.innerHTML = html;
    return e;
  }

  /* 25/09/2026 (ABERTURA): a tela de login passou a NASCER NO HTML
     (painel_modelo.html, bloco >>> ABERTURA), com a animacao em volta -- ela
     aparece no primeiro quadro, antes desta biblioteca chegar. Aqui ela so e'
     LIGADA (recado, clique, Enter) e o botao, que nasce desligado para
     ninguem clicar antes de haver quem atenda, e' liberado. O caminho antigo
     (criar a tela por JS) fica abaixo como reserva, se o bloco sumir. */
  function ligar(fundo) {
    var msg = fundo.querySelector("#ab-msg");
    fundo._setMsg = function (t, ok) {
      msg.textContent = t || "";
      msg.style.color = ok ? "#D5DF66" : "#F4B6B6";
    };
    var bt = fundo.querySelector("#ab-entrar");
    bt.addEventListener("click", entrar);
    bt.disabled = false;
    fundo.querySelector("#ab-senha").addEventListener("keydown", function (e) {
      if (e.key === "Enter") entrar();
    });
    return fundo;
  }

  function overlay() {
    var pronto = document.getElementById("ab-login");
    if (pronto && pronto._setMsg) return pronto;
    if (pronto) return ligar(pronto);

    /* MODELO DOS PAINEIS DO GRUPO (23/09/2026, pedido dele com o print do SE2):
       fundo verde-escuro, caixa central, selo S&D BIOFLOR numa pastilha branca,
       tudo centralizado, botao limao "Abrir painel". Mesmos valores do SE2. */
    var fundo = el("div", "position:fixed;inset:0;z-index:9999;display:flex;align-items:center;" +
      "justify-content:center;background:#1B302F;padding:16px;" +
      "font:14px/1.45 Calibri,Carlito,'Segoe UI',Arial,sans-serif");
    fundo.id = "ab-login";

    var caixa = el("div", "display:flex;flex-direction:column;gap:12px;width:min(92vw,380px);" +
      "background:#24403E;color:#F2F5F1;border:1px solid #3A5654;border-radius:14px;padding:28px;" +
      "box-shadow:0 18px 50px rgba(0,0,0,.45);text-align:center;box-sizing:border-box");
    var campo = "width:100%;box-sizing:border-box;font:inherit;font-size:15px;padding:11px 13px;" +
      "background:#1B302F;color:#F2F5F1;border:1px solid #3A5654;border-radius:9px;outline:none;text-align:center";
    caixa.innerHTML =
      '<div style="width:66px;height:66px;margin:0 auto 6px;background:#fff;border-radius:12px;padding:4px;' +
      'box-sizing:border-box;display:flex;align-items:center;justify-content:center;box-shadow:0 6px 18px rgba(0,0,0,.35)">' +
      '<img src="logo-sd.png" alt="S&amp;D Bioflor" style="width:100%;height:100%;display:block;object-fit:contain"></div>' +
      '<h1 style="margin:0;font-size:19px;font-weight:700;color:#F2F5F1">Análise de Boletos</h1>' +
      '<p style="margin:0 0 4px;font-size:13px;color:#A9BDB9">Conteúdo restrito ao Grupo S&amp;D. Informe e-mail e senha para abrir.</p>' +
      '<input id="ab-email" type="email" placeholder="e-mail" autocomplete="username" style="' + campo + '">' +
      '<input id="ab-senha" type="password" placeholder="senha" autocomplete="current-password" style="' + campo + '">' +
      '<button id="ab-entrar" type="button" style="width:100%;font:inherit;font-size:14px;font-weight:700;cursor:pointer;' +
      'padding:11px;background:linear-gradient(135deg,#D5DF66,#C0D15E);color:#1B302F;border:0;border-radius:9px">Abrir painel</button>' +
      '<p id="ab-msg" style="margin:0;font-size:12.5px;min-height:16px"></p>';

    fundo.appendChild(caixa);
    document.body.appendChild(fundo);
    return ligar(fundo);
  }

  /* o maestro da abertura (painel_modelo.html); ausente = segue sem ela */
  function A() { return window.__ABERTURA__ || null; }

  function mostrarLogin(t, ok) { document.documentElement.classList.remove("acesso-confirmado");
    var o = overlay();
    o.style.display = "flex";
    /* recado de ERRO (ou tela limpa) = volta para o formulario; "Entrando..."
       (ok) mantem a leitura na tela */
    if (!ok && A()) A().falhou();
    o._setMsg(t || "", ok);   /* limpa o recado anterior ("Carregando...") */
  }
  function esconderLogin() {
    var o = document.getElementById("ab-login");
    if (o) o.style.display = "none";
  }

  /* ---------------- carregar a lib ---------------- */
  function carregarLib() {
    return new Promise(function (res, rej) {
      if (window.supabase && window.supabase.createClient) return res();
      var s = document.createElement("script");
      s.src = LIB;
      s.onload = res;
      s.onerror = function () { rej(new Error("nao consegui carregar a biblioteca do Supabase")); };
      document.head.appendChild(s);
    });
  }

  /* Um link type=recovery gera sessao valida. Sem tela de troca de senha,
     aceitar essa sessao deixaria entrar so com acesso ao e-mail. */
  function ehRecuperacao(sessao) {
    try {
      if (!sessao || !sessao.access_token) return false;
      var corpo = JSON.parse(atob(sessao.access_token.split(".")[1]));
      return corpo && (corpo.aal === "aal0" || corpo.amr || []).some
        ? (corpo.amr || []).some(function (m) { return m.method === "recovery"; })
        : false;
    } catch (e) { return false; }
  }

  /* ---------------- dados ---------------- */

  /* Le a tabela inteira em blocos.
   *
   * ⚠ NAO troque isto por .limit(): o PostgREST do Supabase tem um TETO PROPRIO
   * de linhas por resposta (1000). O .limit(20000) que existia aqui nao vence
   * esse teto -- ele so pede menos, nunca mais. O resultado era a carteira
   * chegando cortada SEM ERRO NENHUM: em 12/08/2026 a carteira passou de 1000
   * ativos ao ganhar a aba da classificacao e 22 titulos sumiram da tela em
   * silencio (os uuid "SF1:" ordenam por ultimo, entao o corte caiu todo neles).
   * Paginar resolve para qualquer tamanho, hoje e depois.
   *
   * A ordem por uuid nao e enfeite: sem ordem estavel, dois blocos podem repetir
   * ou pular linha.
   */
  var BLOCO = 1000;
  var MAX_BLOCOS = 200;             // trava contra laco infinito (200k linhas)

  async function lerTudo(tabela, colunas, filtrar) {
    var tudo = [];
    for (var pagina = 0; pagina < MAX_BLOCOS; pagina++) {
      var q = sb.from(tabela).select(colunas);
      if (filtrar) q = filtrar(q);
      var r = await q.order("uuid", { ascending: true })
                     .range(pagina * BLOCO, pagina * BLOCO + BLOCO - 1);
      if (r.error) throw r.error;
      var lote = r.data || [];
      tudo = tudo.concat(lote);
      // bloco incompleto = acabou. (O teto do servidor nunca devolve mais que
      // BLOCO, entao um bloco cheio significa "pode haver mais".)
      if (lote.length < BLOCO) return tudo;
    }
    throw new Error("carteira grande demais para carregar (" + tudo.length + " linhas)");
  }

  /* ---------------- carregamento SOB DEMANDA (13/08/2026) ----------------
   * Antes, entrar no painel baixava a carteira INTEIRA -- 3.892 linhas, 5,2 MB
   * -- para mostrar uma aba de 97. Com a aba de pedidos a conta passou a doer.
   *
   * Agora sao duas etapas: o login traz so os CABECALHOS (uma linha por aba,
   * uuid "#meta:<aba>") e as MARCACOES; as linhas de cada aba chegam quando
   * alguem abre a aba, e ficam em memoria para nao rebaixar.
   *
   * ⚠ As marcacoes vem INTEIRAS, e nao por aba, de proposito: elas nao dizem a
   * que aba pertencem (a tabela e uma so, por uuid) e sao a fonte de quem esta
   * tratado -- que o painel precisa saber para CONTAR as abas que ainda nem
   * abriu. Sao poucas linhas perto da carteira.
   */
  var marcasPorUuid = {};

  function montarLinha(row) {
    var d = row.dados || {};
    var marca = marcasPorUuid[row.uuid] || {};
    return {
      uuid: row.uuid,
      c: d.c || {}, copia: d.copia || {}, difere: d.difere || {},
      delta: d.delta || {}, forte: !!d.forte,
      alerta: d.alerta || { tipo: "", nf: "" },
      match: d.match || null,
      texto: d.texto || null,
      // o POR QUE dos PC provaveis (aba NF x Pedido, 05/09/2026). ⚠ Esta funcao
      // remonta a linha CAMPO A CAMPO: campo que o publicar_dados.py mandar e
      // nao estiver aqui chega ao navegador e e jogado fora em silencio.
      pcprov: d.pcprov || null,
      selo: d.selo || "", ocr: !!d.ocr,
      feito: marca.feito != null ? marca.feito : !!d.feito,
      tratativa: marca.tratativa || "",
      // tipo de pagamento REAL, informado a mao na aba de associados. So
      // existe na marcacao -- a carteira nunca traz este campo.
      tipo_pgto_real: marca.tipo_pgto_real || "",
      tratado_em: marca.tratado_em || "",
      tratado_por: marca.tratado_por || "",
      quem: marca.quem || "",
      // sem check, a data da marcacao e o que diz QUANDO a NF foi tratada --
      // o painel usa isso para decidir visao futura x visao passado
      atualizado_em: marca.atualizado_em || "",
      // `o` so traz o que difere do exibido (numero cru, data ISO); o resto
      // cai no proprio `c`. Ordenar pelo texto formatado daria ordem errada.
      o: Object.assign({}, d.c || {}, d.o || {}),
      busca: Object.keys(d.c || {}).map(function (k) { return d.c[k]; }).join(" ").toLowerCase(),
    };
  }

  /* As linhas de UMA aba. Chamada pelo painel quando a aba e aberta.
   * ⚠ O filtro e por `dados->>aba`, o mesmo campo que o gerador grava em cada
   * linha -- e o `not like '#meta:%'` tira o cabecalho, que tambem carrega o
   * `aba` e viraria uma linha fantasma na tabela. */
  window.__CARREGAR_LINHAS_ABA__ = async function (id) {
    var linhas = await lerTudo("analise_boletos_titulos", "uuid,dados",
      function (q) {
        return q.eq("ativo", true).eq("dados->>aba", id)
                .not("uuid", "like", "#meta:%");
      });
    return linhas.map(montarLinha);
  };

  async function baixarCarteira() {
    // ETAPA 1: so os cabecalhos. Sao 8 linhas -- uma por aba.
    var metaRows = await lerTudo("analise_boletos_titulos", "uuid,dados",
      function (q) { return q.eq("ativo", true).like("uuid", "#meta:%"); });
    if (!metaRows.length) throw new Error("a carteira está vazia no servidor");
    if (A()) { A().passo("carteira", "feito"); A().passo("marcacoes", "agora"); }

    var m = { data: await lerTudo("analise_boletos_marcacoes",
      "uuid,feito,tratativa,tratado_em,tratado_por,quem,atualizado_em,tipo_pgto_real") };
    marcasPorUuid = {};
    (m.data || []).forEach(function (r) { marcasPorUuid[r.uuid] = r; });

    // VALIDADAS_ACOMP (05/11/2026, "ESSAS NFS VALIDADAS IRAO GERAR UM MARCADOR VERDE EM TODOS OS TITULOS DA CLASSIFICACAO
    // ... VA PELO UUID"): as NFs VALIDADAS no painel ACOMPANHAMENTO CLASSIFICACAO, pela funcao do banco com a MESMA trava das
    // tabelas daqui -> {CAMPO UUID: {p: quem, e: quando, t: texto}}. Falhou = o painel segue igual, so sem o marcador.
    // VALIDADAS_ACOMP2: as 3 situacoes {UUID: {s, p, e, t}}; validacoesOk diz se a leitura deu certo -- sem ela a tela NAO mostra
    // "pendente" em tudo (seria mentira: o banco e que nao respondeu)
    var validacoes = {}, validacoesOk = false;
    try {
      var rv = await sb.rpc("analise_boletos_validacoes");
      if (!rv.error && rv.data && typeof rv.data === "object") { validacoes = rv.data; validacoesOk = true; }
    } catch (e) { /* sem o indicador */ }

    var metas = {}, porAba = {};
    metaRows.forEach(function (row) {
      var d = row.dados || {};
      var aba = d.aba || "associacoes";
      if (d._meta) { metas[aba] = d._meta; porAba[aba] = null; }
    });
    // "Gerado em" e afins valem para a carteira inteira: vem do cabecalho mais
    // novo que existir, nunca de um que ficou para tras.
    var geral = metas[Object.keys(metas)[0]] || null;
    var abas = Object.keys(porAba).map(function (id) {
      var m = metas[id] || {};
      if (m.compacta && m.compacta.length) geral = geral || m;
      return {
        id: id, nome: m.nome || id, cor: m.cor || "azul",
        guia: m.guia || m.nome || id,
        ordem: m.ordem == null ? 99 : m.ordem,
        compacta: m.compacta || [], parcelas: m.parcelas || {},
        pills: m.pills || null, ocr: m.ocr || 0,
        particoes: m.particoes || null,
        // veredito da SE2 (titulos que ja tem boleto lancado ou ja foram
        // baixados). Vem no cabecalho da aba, nao na linha -- a carga nao
        // regrava titulo ja tratado. null = nao houve conferencia.
        se2: m.se2 || null,
        // rotulos dos contadores do resumo; ausente = os rotulos padrao
        resumo: m.resumo || null,
        com_alerta: m.com_alerta || 0, divergentes: m.divergentes || 0,
        // ⚠ `linhas` nasce como lista VAZIA, e nao `null`: assim todo o painel
        // (resumo, sub-abas, pills, drill) continua funcionando sem nenhuma
        // guarda espalhada. Quem diz se ja chegou e o `carregada` -- e e so ele
        // que o desenho consulta para mostrar "carregando" em vez de "vazio".
        linhas: [], carregada: false,
        total: m.total || 0,
        // aba desligada no gerador: o cabecalho continua aqui so para APAGAR do
        // painel a que ja estava no banco -- ver publicar_dados.cabecalho_da_aba
        oculta: !!m.oculta,
      };
    }).filter(function (a) { return a.compacta.length && !a.oculta; });
    if (!geral) throw new Error("carteira sem cabeçalho (_meta)");

    // os titulos vem ordenados por uuid; a ordem das abas e a do gerador
    abas.sort(function (a, b) { return a.ordem - b.ordem; });

    return {
      gerado_em: geral.gerado_em, atualizado_em: geral.atualizado_em,
      salva_em: geral.salva_em || "", sem_codigo: geral.sem_codigo,
      abas: abas,
      // as marcacoes inteiras: e delas que o painel monta quem esta tratado,
      // inclusive das abas que ainda nao foram abertas
      marcacoes: m.data || [],
      validacoes: validacoes,
      validacoesOk: validacoesOk,
    };
  }

  /* Check e tratativa vao para o banco -- uma linha por titulo, para duas
     pessoas mexerem sem uma apagar a marcacao da outra.
     Devolve {ok, erro, relogar} em vez de um booleano: quem chama e a fila do
     painel, que precisa saber POR QUE falhou para decidir entre tentar de novo
     e pedir login. O `.select()` no fim e de proposito -- so contamos como
     gravado o que o Postgres devolveu; sem ele, "sem erro" nao prova escrita. */
  window.__SALVAR_MARCACAO__ = async function (uuid, campos) {
    if (!sb) return { ok: false, erro: "ainda sem conexão com o servidor" };
    var linha = Object.assign({ uuid: uuid }, campos);
    var r;
    try {
      r = await sb.from("analise_boletos_marcacoes")
        .upsert(linha, { onConflict: "uuid" }).select("uuid");
    } catch (e) {
      return { ok: false, erro: (e && e.message) || "falha de rede" };
    }
    if (r.error) {
      var m = r.error.message || "";
      console.error("não consegui gravar a marcação:", m);
      // sessao expirada chega como JWT/401; nesse caso insistir nao resolve
      return {
        ok: false, erro: m,
        relogar: /jwt|token|expired|401|not authenticated/i.test(m),
      };
    }
    if (!r.data || !r.data.length) {
      return { ok: false, erro: "o banco não confirmou a gravação" };
    }
    return { ok: true };
  };

  /* O painel chama isto quando a fila detecta sessao expirada: a tela de login
     volta por cima, e o que estava pendente sobe assim que a pessoa entrar. */
  window.__PEDIR_LOGIN__ = function (msg) { mostrarLogin(msg || "", false); };

  /* 25/09/2026: com a leitura animada na tela, um erro de REDE no login (que
     o signInWithPassword LANCA em vez de devolver) deixaria a abertura girando
     para sempre -- agora todo erro volta ao formulario com o recado. E o Enter
     repetido na senha nao dispara dois logins. */
  var ocupado = false;
  async function entrar() {
    if (ocupado) return;
    var email = (document.getElementById("ab-email").value || "").trim();
    var senha = document.getElementById("ab-senha").value || "";
    if (!email || !senha) return mostrarLogin("Preencha e-mail e senha.");
    if (!sb) return mostrarLogin("A biblioteca do Supabase não carregou. Recarregue a página.");
    ocupado = true;
    try {
      if (A()) A().entrando();
      mostrarLogin("Entrando…", true);
      var r = await sb.auth.signInWithPassword({ email: email, password: senha });
      if (r.error) return mostrarLogin(motivo(r.error));
      await depoisDoLogin();
    } catch (e) {
      mostrarLogin(motivo(e));
    } finally {
      ocupado = false;
    }
  }

  function motivo(e) {
    var m = (e && e.message) || "";
    if (/Invalid login/i.test(m)) return "E-mail ou senha incorretos.";
    if (/Email not confirmed/i.test(m)) return "E-mail ainda não confirmado.";
    if (/rate limit|too many/i.test(m)) return "Muitas tentativas. Aguarde um pouco.";
    return m || "Não consegui entrar.";
  }

  async function depoisDoLogin() {
    var s = await sb.auth.getSession();
    var sessao = s.data && s.data.session;
    if (!sessao) return mostrarLogin("Sessão não iniciada.");
    if (ehRecuperacao(sessao)) {
      await sb.auth.signOut();
      return mostrarLogin("Link de recuperação não serve para entrar. Use sua senha.");
    }
    if (A()) { A().passo("acesso", "feito"); A().passo("carteira", "agora"); }
    try {
      var dados = await baixarCarteira();
      document.documentElement.classList.add("acesso-confirmado");
      /* com a abertura, quem tira a tela e' ela (portas abrindo) quando a aba
         inicial chegar -- com prazo duro dentro dela; sem ela, some como antes */
      if (A()) A().carteiraEntregue(); else esconderLogin();
      // A promessa so resolve uma vez; num segundo login (sessao que expirou no
      // meio do trabalho) e preciso reentregar a carteira na mao, senao a tela
      // fica com os dados velhos e a fila subiria por baixo do pano.
      if (entregue && window.__INICIAR_PAINEL__) window.__INICIAR_PAINEL__(dados);
      else { entregue = true; resolver(dados); }
    } catch (e) {
      // RLS negando aparece aqui: autenticou, mas nao esta autorizado.
      var m = (e && e.message) || "";
      await sb.auth.signOut();
      mostrarLogin(/permission|denied|policy/i.test(m)
        ? "Sua conta não tem acesso a este painel."
        : "Não consegui carregar a carteira: " + m);
    }
  }

  /* ENTRADA PELO HUB (19/10/2026, "ABRIR OS PAINEIS DIRETO PELO HUB"): o card do HUB (SISTEMA INTEGRADO BIOFLOR)
     traz um passe assinado no fragmento (#hub=...). O passe sai do endereco na hora e vai para a funcao hub-sso
     deste projeto (confere a assinatura, 60 s, uma vez so, so as contas do HUB); ela devolve um codigo que vira a
     sessao normal da conta -- a mesma que a senha abriria, com as mesmas permissoes. Sem passe, ou passe
     recusado: nada muda, fica a tela de senha. */
  async function hubEntrar(cliente) {
    var m = /(?:^#|&)hub=([^&]+)/.exec(location.hash || "");
    if (!m) return false;
    try { history.replaceState(null, document.title, location.pathname + location.search); } catch (e) {}
    try {
      var r = await fetch(SUPABASE_URL + "/functions/v1/hub-sso", { method: "POST", headers: { "Content-Type": "application/json", apikey: SUPABASE_KEY, Authorization: "Bearer " + SUPABASE_KEY }, body: JSON.stringify({ passe: decodeURIComponent(m[1]) }) });
      var j = r.ok ? await r.json() : null;
      if (!j || !j.codigo) return false;
      var t = await fetch(SUPABASE_URL + "/auth/v1/token?grant_type=refresh_token", { method: "POST", headers: { "Content-Type": "application/json", apikey: SUPABASE_KEY }, body: JSON.stringify({ refresh_token: j.codigo }) });
      var k = t.ok ? await t.json() : null;
      if (!k || !k.access_token || !k.refresh_token) return false;
      var s = await cliente.auth.setSession({ access_token: k.access_token, refresh_token: k.refresh_token });
      return !!(s && s.data && s.data.session);
    } catch (e) { return false; }
  }

  async function iniciar() {
    try {
      await carregarLib();
    } catch (e) {
      return mostrarLogin(e.message);
    }
    sb = window.supabase.createClient(SUPABASE_URL, SUPABASE_KEY, {
      auth: { persistSession: true, storage: window.sessionStorage /* 27/10/2026: sessao so desta aba -- o F5 nao derruba o login do HUB; fechar a aba encerra */, autoRefreshToken: true, detectSessionInUrl: false },
    });
    window.__SB_PAINEL__ = sb;

    // Faxina: versoes antigas podiam ter gravado sessao aqui.
    try {
      Object.keys(localStorage).forEach(function (k) {
        if (/^sb-.*-auth-token$/.test(k)) localStorage.removeItem(k);
      });
    } catch (e) {}

    await hubEntrar(sb);   // ENTRADA PELO HUB (acima): passe valido = a sessao abaixo ja existe e o painel abre
    var s = await sb.auth.getSession();
    if (s.data && s.data.session) return depoisDoLogin();
    mostrarLogin();
  }

  /* 23/09/2026: LIMITE DE INATIVIDADE (1 h sem mexer -> aviso de 60 s e sai).
     A fila de marcacoes mora no painel (localStorage; pendentes()/drenar()):
     o limite forca a fila e so sai com ela VAZIA e nada no ar. Fila que nao
     esvazia = NAO sai (o que foi marcado continua guardado no navegador).
     Sair = signOut so desta aba + recarga, de volta a tela de senha. */
  function filaDoPainel() {
    try { return { n: pendentes(), noAr: !!drenando, drenar: drenar }; }
    catch (e) { return null; }       /* painel sem a fila: nao arrisca sair */
  }
  if (window.LimiteInatividade) window.LimiteInatividade.iniciar({
    minutos: 60,
    logado: function () {
      var o = document.getElementById("ab-login");
      return entregue && !(o && o.style.display !== "none");
    },
    gravar: async function () {
      var fim = Date.now() + 60000, f;
      while (Date.now() < fim) {
        f = filaDoPainel();
        if (!f) return false;
        if (!f.n && !f.noAr) return true;
        if (!f.noAr) await f.drenar();
        f = filaDoPainel();
        if (f && !f.n && !f.noAr) return true;
        await new Promise(function (r) { setTimeout(r, 2000); });
      }
      f = filaDoPainel();
      return !!f && !f.n && !f.noAr;
    },
    cliente: function () { return sb; }
  });

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", iniciar);
  } else {
    iniciar();
  }
})();
