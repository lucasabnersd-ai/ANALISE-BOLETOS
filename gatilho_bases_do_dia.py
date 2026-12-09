#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""gatilho_bases_do_dia.py - atualiza o painel SOZINHO, mas so depois das 3 bases.

Pedido dele em 29/09/2026: "AUTOMATIZE O PAINEL ANALISE BOLETOS PARA ATUALIZAR
SOMENTE APOS ATUALIZAR A SC7 SF1 E SE2 O MESMO DIA".

O Agendador do Windows roda este arquivo a cada 10 minutos (tarefa
"PAINEL ANALISE BOLETOS - atualizar apos SC7 SF1 SE2"). Em cada passada ele
olha as tres bases em ...\\LUCAS ABNER ARAUJO\\BASES GENERICOS:

    SC7.xlsx
    SF1.xlsx
    SE2 - POSICAO DIARIA.xlsx   (achada por curinga: o nome tem cedilha e til)

e SO dispara o ATUALIZAR_PAINEL.cmd quando as TRES valem ao mesmo tempo:

  1. foram gravadas HOJE;
  2. foram gravadas DEPOIS da ultima rodada que este gatilho fez com sucesso
     -- ou seja, as tres de novo, e nao so uma delas (regra "somente apos");
  3. estao paradas ha pelo menos ESTAVEL_MIN minutos (a gravacao terminou e o
     OneDrive ja trouxe o arquivo inteiro).

Se faltar uma, nao faz nada e espera a proxima passada. Publicar com duas bases
de hoje e uma de ontem e justamente o que ele pediu para nao acontecer.

DEPOIS da 1a rodada do dia (23/11/2026, "AJUSTE PARA SEMPRE BUSCAR RELATORIOS
MAIS RECENTES SE ATUALIZAR AS BASES"): QUALQUER base (SC7, SF1, SE2, SEFAZ,
SC1) salva com DADO NOVO faz o painel rodar de novo com as mais recentes -- nao
precisa mais as tres de novo. No fim de cada rodada ele confere se alguma base
mudou enquanto rodava (VERIFICACAO no log e CONFERENCIA na tela).

Antes do painel roda o CLIQUE_PARA_IMPORTAR_RET_BOLETOS_ITAU.CMD (pedido dele
29/09/2026): ele atualiza a BOLETOS ITAU.xlsx que o associador le. Se o Itau
der erro, o painel NAO roda (conta como falha e tenta de novo).

A rodada abre numa JANELA VISIVEL (regra dele: script diz sempre se esta
rodando), e no fim sobe um aviso na tela: CONCLUIDO ou TERMINOU COM ERRO, com
hora e duracao. Deu erro -> tenta de novo na passada seguinte, ate TENTATIVAS
vezes por dia; depois para e avisa.

Quem rodar o ATUALIZAR_PAINEL.cmd a mao depois das tres bases nao ganha uma
segunda rodada automatica: o dev.html (escrito pelo passo [2/10]) mais novo que
as tres bases conta como "ja atualizado".

Uso manual:
    python gatilho_bases_do_dia.py            # uma passada (o que o Agendador faz)
    python gatilho_bases_do_dia.py --status   # so diz o que faria, nao roda nada
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import zipfile
import os
import subprocess
import sys
import time
from datetime import datetime, timedelta
from pathlib import Path

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI))
from caminhos import bases_genericos, pasta_analises, raiz_lucas  # noqa: E402

CMD = AQUI / "ATUALIZAR_PAINEL.cmd"
DEV_HTML = AQUI / "dev.html"
DADOS = AQUI / "DADOS"
ESTADO = DADOS / "gatilho_bases_estado.json"
LOG = DADOS / "gatilho_bases.log"

# Minutos que cada base precisa estar parada antes de valer. Cobre a gravacao
# do Excel e o OneDrive terminando de baixar o arquivo da outra maquina.
ESTAVEL_MIN = 3
# Tentativas por dia quando a rodada termina com erro.
TENTATIVAS = 3
# Prazo de cada etapa (Itau e ATUALIZAR_PAINEL.cmd). De 19 a 23/11 o painel levou 45-55 min; em 24/11, com a maquina
# lenta (so ~0,5 GB de memoria livre: ler a SE2 passou de ~2 para 20 min), levou 81 min e depois estourou os 90
# (codigo 124 as 11:30, cortada no passo [7/10] quando faltavam ~15 min). 180 da folga e ainda corta rodada travada.
PRAZO_RODADA_S = 180 * 60


def agora() -> datetime:
    return datetime.now()


def hhmm(d: datetime) -> str:
    return d.strftime("%d/%m %H:%M")


def registrar(msg: str) -> None:
    DADOS.mkdir(parents=True, exist_ok=True)
    linha = f"{agora():%Y-%m-%d %H:%M:%S}  {msg}"
    with LOG.open("a", encoding="utf-8") as f:
        f.write(linha + "\n")
    try:
        print(linha, flush=True)
    except Exception:  # pythonw nao tem console
        pass


def ler_estado() -> dict:
    try:
        return json.loads(ESTADO.read_text(encoding="utf-8"))
    except Exception:
        return {}


def gravar_estado(estado: dict) -> None:
    DADOS.mkdir(parents=True, exist_ok=True)
    tmp = ESTADO.with_suffix(".tmp")
    tmp.write_text(json.dumps(estado, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(tmp, ESTADO)


def achar_bases() -> dict[str, Path | None]:
    pasta = bases_genericos()
    se2 = [p for p in pasta.glob("SE2 - POSI*O DIARIA.xlsx") if "copia" not in p.name.lower()]
    return {
        "SC7": pasta / "SC7.xlsx" if (pasta / "SC7.xlsx").is_file() else None,
        "SF1": pasta / "SF1.xlsx" if (pasta / "SF1.xlsx").is_file() else None,
        "SE2": se2[0] if se2 else None,
    }


def assinatura_dados(p: Path) -> str:
    """O que MUDA quando muda o DADO, e nao quando o arquivo so e salvo de novo.

    O .xlsx e um zip: o CRC de cada planilha (xl/worksheets/*.xml) e das
    strings (xl/sharedStrings.xml) ja esta gravado no indice do zip, entao ler
    e instantaneo mesmo na SE2 de 15 MB. Salvar sem mexer em nada muda a data
    do arquivo e o docProps (carimbo de quem salvou), mas nao esses CRCs.
    Pedido dele 30/09/2026: atualizar "quando houver dados novos"."""
    with zipfile.ZipFile(p) as z:
        partes = sorted(
            f"{i.filename}:{i.CRC}:{i.file_size}"
            for i in z.infolist()
            if i.filename.startswith(("xl/worksheets/", "xl/sharedStrings"))
        )
    return hashlib.sha1("|".join(partes).encode()).hexdigest()[:16]


def avisar_na_tela(dados: dict) -> None:
    """Tela de aviso no MODELO DA SE2 E DO SC7 (notificar_painel_atualizado.pyw,
    copia do SC7 -- pedido dele 30/09/2026), num processo SOLTO: a tarefa nao
    fica presa esperando alguem fechar. Uma tela nova fecha a anterior."""
    exe = Path(sys.executable)
    pyw = exe.with_name("pythonw.exe")
    args = [str(pyw if pyw.is_file() else exe), str(AQUI / "notificar_painel_atualizado.pyw"),
            "--titulo", dados["titulo"]]
    for rotulo, valor in dados.get("linhas", []):
        args += ["--linha", f"{rotulo}: {valor}" if rotulo else valor]
    if dados.get("detalhes") or dados.get("status") == "erro":
        args += ["--botao", "detalhes", "--detalhes", str(dados.get("detalhes") or LOG)]
    try:
        subprocess.Popen(
            args,
            cwd=str(AQUI),
            stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            # sem console + fora do job da tarefa: a tela vive depois que ela acaba
            creationflags=0x08000000 | 0x01000000,
            close_fds=True,
        )
    except OSError:
        try:
            subprocess.Popen(args, cwd=str(AQUI), creationflags=0x08000000, close_fds=True)
        except Exception as e:
            registrar(f"(nao consegui mostrar o aviso na tela: {e})")


def achar_sefaz() -> Path | None:
    """A SEFAZ.xlsx (pasta ANALISES BOLETOS), achada pelo caminhos.py."""
    p = pasta_analises() / "SEFAZ.xlsx"
    return p if p.is_file() else None


def achar_sc1() -> Path | None:
    """A SC1.xlsx (BASES GENERICOS), gravada pelo VIGIA BASES GENERICOS desde
    23/10/2026. O painel le ela no --base-sc1 (quem solicitou o pedido)."""
    p = bases_genericos() / "SC1.xlsx"
    return p if p.is_file() else None


def achar_avulsas() -> dict[str, Path]:
    """Bases que NAO abrem o dia, mas com dado novo depois da rodada de hoje
    fazem o painel rodar de novo (regra B): SEFAZ e SC1."""
    achadas = {"SEFAZ": achar_sefaz(), "SC1": achar_sc1()}
    return {n: p for n, p in achadas.items() if p}


# ---------------------------------------------------------------- DDA DO ITAU (03/12/2026) ---
# Pedido dele: "AJUSTE O VIGIA/AGENTE PARA IDENTIFICAR QUANDO EU SALVAR OS DOIS ARQUIVOS DO VENCIDOS E A VENCER DO DDA
# DO ITAU E ATUALIZAR AUTOMATICO E INFORMAR COM A TELA DE AVISO".
# Ele baixa os 2 Excel do DDA (DDA_ConsultaBoletosRecebidos_DDMMAAAA_HHMMSS*.xlsx) em Downloads, as vezes com " VENCIDOS"
# / " A VENCER" no fim do nome. A cada passada (10 em 10 min): os de HOJE, parados ha 1 min, vao para a pasta BOLETOS
# VENCIDOS A VENCER com o nome limpo (o dda_exportado.py so le o nome padrao). DDA novo (assinatura dos arquivos do dia
# mais recente diferente da ultima rodada boa) = REGRA D: roda o painel na hora, mesmo sem SC7/SF1/SE2 nova.
import re as _re
import shutil as _shutil

DOWNLOADS = Path.home() / "Downloads"
_NOME_DDA = _re.compile(r"^(DDA_ConsultaBoletosRecebidos_(\d{2})(\d{2})(\d{4})_(\d{6}))[^\\/]*\.xlsx$", _re.I)


def importar_dda_downloads() -> list[str]:
    """Copia para BOLETOS VENCIDOS A VENCER os DDA de HOJE salvos em Downloads (so os parados ha 1 min)."""
    import dda_exportado
    copiados = []
    if not DOWNLOADS.is_dir():
        return copiados
    hoje = agora().date()
    for arq in DOWNLOADS.glob("DDA_ConsultaBoletosRecebidos_*.xlsx"):
        m = _NOME_DDA.match(arq.name)
        if not m or arq.name.startswith("~$"):
            continue
        try:
            if datetime(int(m[4]), int(m[3]), int(m[2])).date() != hoje:
                continue
            st = arq.stat()
            if time.time() - st.st_mtime < 60:
                continue                                   # ainda baixando
            destino = dda_exportado.PASTA / (m[1] + ".xlsx")
            if destino.is_file() and destino.stat().st_size == st.st_size:
                continue
            dda_exportado.PASTA.mkdir(parents=True, exist_ok=True)
            _shutil.copy2(arq, destino)
            copiados.append(destino.name)
        except Exception as e:  # noqa: BLE001 -- arquivo aberto/baixando: tenta na proxima passada
            registrar(f"DDA: nao consegui copiar {arq.name} agora ({type(e).__name__}); tento na proxima passada")
    if copiados:
        registrar("DDA: copiado(s) de Downloads para BOLETOS VENCIDOS A VENCER: " + ", ".join(copiados))
    return copiados


def assinatura_dda() -> tuple[str, list[Path]]:
    """Assinatura dos DDA do dia mais recente na pasta ('' se nao ha nenhum)."""
    import dda_exportado
    arqs = dda_exportado.arquivos_do_dia()
    h = hashlib.sha256()
    for a in arqs:
        st = a.stat()
        h.update(f"{a.name}|{st.st_size}\n".encode())
    return (h.hexdigest() if arqs else ""), arqs


def situacao() -> tuple[bool, str, dict]:
    """(pode_rodar, motivo, info).

    Tres jeitos de rodar (o resto espera):
      A. REGRA DO DIA: SC7, SF1 e SE2 gravadas HOJE, as tres depois da ultima
         rodada boa, com pelo menos um dado novo (inclui a SEFAZ, se mudou).
      B. QUALQUER BASE COM DADO NOVO DEPOIS DA RODADA DE HOJE -> roda de novo
         com as mais recentes. Era so SEFAZ (01/10/2026) e SC1 (23/10/2026);
         em 23/11/2026 ("BAIXEI UMA NOVA SE2 E NAO PUXOU" + "AJUSTE PARA
         SEMPRE BUSCAR RELATORIOS MAIS RECENTES SE ATUALIZAR AS BASES") passou
         a valer tambem para SC7, SF1 e SE2: antes, a SE2 baixada de novo as
         10:09 ficou esperando a SC7 e a SF1 serem salvas de novo e o painel
         seguiu com a SE2 das 07:45. O dia continua abrindo so com as 3 de
         hoje (regra A); SEFAZ e SC1 sozinhas nao abrem o dia.
      C. NOVA TENTATIVA: a ultima rodada deu erro (ate TENTATIVAS por dia) ->
         repete com as mesmas bases, sem exigir que as 3 sejam salvas de novo.
         Antes de 01/10/2026 essa exigencia barrava a repeticao: o erro das
         10:10 daquele dia (janela fechada) teria deixado o painel parado."""
    estado = ler_estado()
    hoje = agora().date()
    bases = achar_bases()
    faltando = [n for n, p in bases.items() if p is None]
    if faltando:
        return False, "nao achei a base: " + ", ".join(faltando), {}
    avulsas = achar_avulsas()

    # D. (03/12/2026) DDA do Itau novo salvo por ele: roda na hora, com as SC7/SF1/SE2 que houver.
    try:
        assin_dda, arqs_dda = assinatura_dda()
    except Exception:  # noqa: BLE001
        assin_dda, arqs_dda = "", []
    if assin_dda and assin_dda != estado.get("ultima_ok_dda"):
        nome_dia = arqs_dda[0].name.split("_")[2]
        dia_dda = f"{nome_dia[:2]}/{nome_dia[2:4]}/{nome_dia[4:]}"
        falhas_d = estado.get("falhas", {}).get(hoje.isoformat(), 0)
        if falhas_d < TENTATIVAS:
            return True, f"DDA DO ITAU NOVO salvo ({len(arqs_dda)} arquivo(s) de {dia_dda})", {
                "bases": {}, "dda": assin_dda, "dda_txt": f"{len(arqs_dda)} arquivo(s) de {dia_dda}"}

    datas = {n: datetime.fromtimestamp(p.stat().st_mtime) for n, p in bases.items()}
    datas_avulsas = {n: datetime.fromtimestamp(p.stat().st_mtime) for n, p in avulsas.items()}
    info = {"bases": {n: d.isoformat(timespec="seconds") for n, d in {**datas, **datas_avulsas}.items()}}
    resumo = " | ".join(f"{n} {hhmm(datetime.fromisoformat(d))}" for n, d in info["bases"].items())

    velhas = [n for n, d in datas.items() if d.date() != hoje]
    if velhas:
        return False, f"esperando {', '.join(velhas)} de hoje ({resumo})", info

    falhas = estado.get("falhas", {}).get(hoje.isoformat(), 0)
    if falhas >= TENTATIVAS:
        return False, f"ja deu erro {falhas} vezes hoje; parei de tentar (rode o ATUALIZAR_PAINEL.cmd a mao)", info

    envolvidas = {**bases, **avulsas}
    todas_datas = {**datas, **datas_avulsas}

    recentes = [n for n, d in todas_datas.items() if agora() - d < timedelta(minutes=ESTAVEL_MIN)]
    if recentes:
        return False, f"{', '.join(recentes)} acabou de ser gravada; espero {ESTAVEL_MIN} min parada", info

    try:
        dados = {n: assinatura_dados(p) for n, p in envolvidas.items()}
    except Exception as e:  # zip incompleto = ainda gravando / OneDrive trazendo
        return False, f"nao consegui ler o conteudo das bases ainda ({type(e).__name__}); espero", info
    info["dados"] = dados
    anteriores = estado.get("ultima_ok_dados") or {}
    info["novas"] = [n for n in dados if dados[n] != anteriores.get(n)]

    # C. a ultima rodada deu erro hoje: repete.
    if falhas and str(estado.get("ultimo_motivo", "")).startswith("erro"):
        return True, f"NOVA TENTATIVA ({falhas + 1} de {TENTATIVAS}) depois do erro da ultima rodada ({resumo})", info

    ultima_ok = estado.get("ultima_ok_inicio")
    ultima_ok = datetime.fromisoformat(ultima_ok) if ultima_ok else None

    pendentes = [n for n, d in datas.items() if ultima_ok and d <= ultima_ok]
    if pendentes:
        # B. (23/11/2026) o painel ja rodou HOJE: QUALQUER base (SC7, SF1, SE2, SEFAZ, SC1) com dado novo depois disso
        # manda rodar de novo, com as mais recentes. Antes so SEFAZ/SC1 mandavam e a SE2 nova das 10:09 ficou de fora.
        mandam = [n for n, d in todas_datas.items()
                  if ultima_ok and ultima_ok.date() == hoje and d > ultima_ok and n in info["novas"]]
        if mandam:
            return True, f"{', '.join(mandam)} com dado novo depois da rodada de {hhmm(ultima_ok)} ({resumo})", info
        salvas = [n for n, d in todas_datas.items() if ultima_ok and d > ultima_ok]
        if salvas:
            return False, (
                f"painel ja atualizado as {hhmm(ultima_ok)}; {', '.join(salvas)} salva(s) de novo depois, "
                f"mas SEM dado novo ({resumo})"
            ), info
        return False, f"painel ja atualizado as {hhmm(ultima_ok)} com as bases mais recentes ({resumo})", info

    # A. as 3 sao de hoje e mais novas que a ultima rodada boa.
    mais_nova = max(todas_datas.values())
    if DEV_HTML.is_file():
        dev = datetime.fromtimestamp(DEV_HTML.stat().st_mtime)
        if dev > mais_nova and not falhas:
            info["manual"] = dev.isoformat(timespec="seconds")
            return False, f"painel ja foi atualizado a mao as {hhmm(dev)}, depois das bases", info

    if not info["novas"]:
        return False, (
            f"as bases foram salvas de novo mas SEM dado novo desde a rodada de "
            f"{hhmm(ultima_ok) if ultima_ok else '?'} -- nao atualizo ({resumo})"
        ), info

    return True, f"as 3 bases de hoje estao prontas, dado novo em {', '.join(info['novas'])} ({resumo})", info


def mudaram_durante(info: dict) -> list[str]:
    """23/11/2026 ("SEMPRE PUXAR E VERIFICAR OS RELATORIOS MAIS RECENTES APOS ATUALIZAR"): no fim da rodada, confere se
    alguma base mudou de DADO enquanto o painel rodava (~55 min). Mudou = a passada seguinte roda de novo (regra B,
    porque a base ficou mais nova que o inicio desta rodada); aqui so avisa no log e na tela. Sem como ler agora (base
    sendo gravada) = nao avisa, e a passada seguinte decide do mesmo jeito."""
    antes = info.get("dados") or {}
    mudou = []
    for n, p in {**achar_bases(), **achar_avulsas()}.items():
        if not p or n not in antes:
            continue
        try:
            if assinatura_dados(p) != antes[n]:
                mudou.append(n)
        except Exception:  # noqa: BLE001
            mudou.append(n)
    return mudou


def achar_cmd_itau() -> Path | None:
    """O CLIQUE_PARA_IMPORTAR_RET_BOLETOS_ITAU.CMD, procurado a partir da raiz
    (a pasta AUTOMACOES LUCAS tem cedilha e til: sempre curinga)."""
    for pasta in raiz_lucas().glob("AUTOMA*"):
        cmd = pasta / "CLIQUE_PARA_IMPORTAR_RET_BOLETOS_ITAU" / "CLIQUE_PARA_IMPORTAR_RET_BOLETOS_ITAU.CMD"
        if cmd.is_file():
            return cmd
    return None


LOG_RODADAS = DADOS / "rodadas"


def rodar_cmd(cmd: Path, sem_pausa_por_nul: bool = False, titulo: str = "RODANDO") -> int:
    """Roda o .cmd SEM JANELA, com toda a saida gravada em DADOS/rodadas/.

    22/10/2026: tres rodadas morreram no mesmo dia com 0xC000013A (11:48, 12:05,
    12:23) em passos diferentes -- associacao, montagem, alertas. Esse codigo e
    a JANELA DO CONSOLE sendo fechada (no Windows 11 ela abre como aba do
    Terminal; fechar o Terminal mata todas as abas), nao erro do script. Ate
    01/10 a defesa era o titulo "NAO FECHE ESTA JANELA", e nao bastou. Agora
    nao existe janela para fechar: o aviso de que esta rodando e a tela S & D
    BIOFLOR do comeco (com VER DETALHES abrindo este log ao vivo), e o de fim
    e a tela de CONCLUIDO/ERRO -- [[feedback_script_avisa_fim_ou_rodando]].
    A rodada sem janela foi provada inteira em 22/10 12:24 (mesmo modo)."""
    env = dict(os.environ)
    env["PAINEL_SEM_PAUSA"] = "1"        # sem "pressione qualquer tecla"
    env["ASSOCIADOR_SEM_PAUSA"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"   # sem janela: saida em arquivo, sempre UTF-8 (04/11)
    env["PYTHONUTF8"] = "1"
    LOG_RODADAS.mkdir(parents=True, exist_ok=True)
    nome = f"{agora():%Y%m%d_%H%M%S}_{cmd.stem}.log"
    log = LOG_RODADAS / nome
    registrar(f"   saida desta etapa: {log}")
    with open(log, "wb") as saida:
        # stdin = NUL: os `pause` do .cmd (o do Itau nao tem chave) passam direto.
        proc = subprocess.Popen(
            ["cmd.exe", "/d", "/c", "call", str(cmd)],
            cwd=str(cmd.parent),
            env=env,
            stdin=subprocess.DEVNULL,
            stdout=saida,
            stderr=subprocess.STDOUT,
            creationflags=0x08000000,  # CREATE_NO_WINDOW
        )
        try:
            codigo = proc.wait(timeout=PRAZO_RODADA_S)
        except subprocess.TimeoutExpired:
            # 24/11/2026: o proc.kill() so matava o cmd.exe; o python do passo que estava rodando
            # (alerta_inclusao.py) ficou ORFAO, rodando sozinho depois do erro. taskkill /T derruba a
            # arvore inteira (cmd + python + o que ele abriu).
            registrar(f"   PRAZO de {PRAZO_RODADA_S // 60} min estourado -- derrubando a etapa inteira (cmd e filhos)")
            subprocess.run(["taskkill", "/PID", str(proc.pid), "/T", "/F"],
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                           creationflags=0x08000000)
            try:
                proc.wait(timeout=60)
            except subprocess.TimeoutExpired:
                proc.kill()
            codigo = 124
    rodar_cmd.ultimo_log = log
    return codigo


def rodar_itau() -> int:
    """Passo 0 (pedido dele 29/09/2026): importar os RET/DDA do Itau ANTES do
    painel. Ele grava a BOLETOS ITAU.xlsx, que o associador le no [1/10] do
    ATUALIZAR_PAINEL.cmd -- rodar depois seria publicar com o DDA de ontem."""
    cmd = achar_cmd_itau()
    if cmd is None:
        registrar("ERRO: nao achei o CLIQUE_PARA_IMPORTAR_RET_BOLETOS_ITAU.CMD")
        return 1
    registrar("[ITAU] importando RET/DDA do Itau antes do painel...")
    inicio = time.time()
    codigo = rodar_cmd(cmd, sem_pausa_por_nul=True, titulo="ITAU RET (antes do painel ANALISE BOLETOS)")
    # O .CMD do Itau nao termina com `exit /b`: o codigo que chega aqui e o do
    # ultimo comando, nao o do Python. Quem diz a verdade e a linha
    # "Codigo de saida: N" que ele escreve no log desta rodada.
    logs = sorted(
        (p for p in (cmd.parent / "IMPORTACAO_ITAU" / "logs").glob("importar_txt_itau_*.log")
         if p.stat().st_mtime >= inicio - 5),
        key=lambda p: p.stat().st_mtime,
    )
    if not logs:
        registrar("[ITAU] ERRO: a rodada nao deixou log -- nao sei se importou")
        return codigo or 1

    texto = logs[-1].read_text(encoding="latin-1", errors="replace")
    achado = re.findall(r"Codigo de saida:\s*(\d+)", texto)
    codigo = int(achado[-1]) if achado else 1
    registrar(f"[ITAU] terminou com codigo {codigo} ({logs[-1].name})")
    return codigo


def rodar_painel() -> int:
    codigo = rodar_itau()
    if codigo != 0:
        # Sem o DDA do dia o painel sairia com os boletos de ontem sem ninguem
        # perceber: para aqui e tenta a rodada inteira de novo em 10 min.
        return codigo
    registrar("[PAINEL] rodando ATUALIZAR_PAINEL.cmd...")
    return rodar_cmd(CMD, titulo="PAINEL ANALISE BOLETOS ATUALIZANDO")


# 16/11/2026 ("AJUSTE PARA O SCRIPT DE ATUALIZACAO QUE ATUALIZA O ANALISE BOLETO ATUALIZAR ELA"): a aba ASSOCIACAO BOLETOS
# (HENRIQUE) e as de boletos vencidos / a vencer moram no painel ACOMPANHAMENTO CLASSIFICACAO e leem DADOS/analise_boletos.json.
# Assim que a rodada daqui termina bem, chama o atualizador de la na hora (antes ficava esperando o vigia de 30 min). O de la
# so trabalha se a carga mudou, tem trava propria e testa antes de publicar; se a chamada falhar, o vigia de 30 min continua cobrindo.
ACOMP = Path(r"C:\Users\lucas\PAINEIS_REPOS\ACOMPCLASSIFICACAO\auto_classificacao.pyw")


def atualizar_acomp() -> None:
    if not ACOMP.is_file():
        registrar("[ACOMP] auto_classificacao.pyw nao encontrado -- o painel ACOMPANHAMENTO CLASSIFICACAO fica para o vigia de 30 min")
        return
    py = Path(sys.executable)
    pyw = py.with_name("pythonw.exe")
    try:
        # DETACHED + NEW_PROCESS_GROUP: o pythonw nao morre quando este processo termina
        subprocess.Popen([str(pyw if pyw.is_file() else py), str(ACOMP)], cwd=str(ACOMP.parent),
                         stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                         creationflags=0x00000008 | 0x00000200 | 0x08000000, close_fds=True)
        registrar("[ACOMP] chamei o atualizador do ACOMPANHAMENTO CLASSIFICACAO (aba ASSOCIACAO BOLETOS) -- log em .auto/log.txt de la")
    except Exception as e:  # noqa: BLE001 -- nunca derruba o gatilho
        registrar(f"[ACOMP] nao consegui chamar o atualizador ({type(e).__name__}: {e}) -- fica para o vigia de 30 min")


def rodada_em_andamento() -> str:
    """Descreve a rodada do painel que estiver viva agora ('' se nenhuma).

    Olha a linha de comando dos processos (CIM), e nao um arquivo de trava:
    trava em arquivo fica orfa quando a janela e fechada ou a maquina cai, e
    aqui o que importa e se existe processo de verdade rodando."""
    alvo = "ATUALIZAR_PAINEL.cmd|RODAR_ASSOCIADOR_BOLETOS|gerar_painel.py|associador_boletos_totvs.py|publicar_dados.py"
    ps = (
        "Get-CimInstance Win32_Process | Where-Object { $_.ProcessId -ne " + str(os.getpid())
        + " -and $_.Name -ne 'powershell.exe' -and $_.CommandLine -match '" + alvo.replace(".", "\\.") + "' } | "
        "ForEach-Object { '{0} desde {1:HH:mm}' -f $_.Name, $_.CreationDate }"
    )
    try:
        r = subprocess.run(
            ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps],
            capture_output=True, text=True, timeout=60,
            creationflags=0x08000000,  # sem janela
        )
        vivos = [l.strip() for l in r.stdout.splitlines() if l.strip()]
        return ", ".join(vivos[:3])
    except Exception as e:  # sem como olhar: segue, como era antes da trava
        registrar(f"(nao consegui conferir se ha rodada viva: {e})")
        return ""


# UMA PASSADA POR VEZ (23/10/2026): alem da tarefa de 10 min, o VIGIA PAINEIS chama este arquivo assim que uma base e
# gravada. Duas passadas no mesmo minuto passariam as duas pela rodada_em_andamento() (o Itau vem antes do cmd do
# painel e nao aparece nela) e o painel rodaria dobrado. A 2a passada sai calada; a trava de processo morto e ignorada.
VEZ = DADOS / "gatilho_passada.lock"


def pid_vivo(pid: int) -> bool:
    import ctypes
    h = ctypes.windll.kernel32.OpenProcess(0x1000, False, int(pid))   # PROCESS_QUERY_LIMITED_INFORMATION
    if not h:
        return False
    codigo = ctypes.c_ulong()
    ctypes.windll.kernel32.GetExitCodeProcess(h, ctypes.byref(codigo))
    ctypes.windll.kernel32.CloseHandle(h)
    return codigo.value == 259                                         # STILL_ACTIVE


def pegar_vez() -> bool:
    DADOS.mkdir(parents=True, exist_ok=True)
    for _ in range(2):
        try:
            fd = os.open(str(VEZ), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        except FileExistsError:
            try:
                pid = int(VEZ.read_text(encoding="utf-8").split()[0])
            except (OSError, ValueError, IndexError):
                pid = 0
            try:
                idade = time.time() - VEZ.stat().st_mtime
            except OSError:
                continue
            if (pid and pid_vivo(pid)) or (not pid and idade < 30):
                return False
            try:
                VEZ.unlink()                                # de passada que morreu
            except OSError:
                return False
            continue
        with os.fdopen(fd, "w", encoding="utf-8") as fh:
            fh.write(f"{os.getpid()} {agora():%d/%m/%Y %H:%M:%S}")
        return True
    return False


def soltar_vez() -> None:
    try:
        if VEZ.read_text(encoding="utf-8").split()[0] == str(os.getpid()):
            VEZ.unlink()
    except (OSError, IndexError):
        pass


# 09/12/2026 ("AJUSTE PARA ESSE PAINEL [GESTOR TITULOS] SER SEMPRE O PRIMEIRO A ATUALIZAR COM PRIORIDADE MAXIMA"): enquanto o
# auto_classificacao.pyw (PAINEIS_REPOS\ACOMPCLASSIFICACAO) atualiza o GESTOR ele deixa VIGIA_PAINEIS\prioridade_gestor.json com o pid
# dele. Esta passada espera ele terminar (ate 30 min) antes de ler as bases -- passagem preferencial: o GESTOR sobe primeiro e com a
# maquina livre. Qualquer erro aqui = segue como antes. (O GESTOR le a carga DESTE painel depois, quando ela muda.)
PRIORIDADE_GESTOR = Path(os.environ.get("USERPROFILE", str(Path.home()))) / "VIGIA_PAINEIS" / "prioridade_gestor.json"
ESPERA_GESTOR_MAX_S = 30 * 60


def gestor_atualizando() -> dict | None:
    try:
        s = json.loads(PRIORIDADE_GESTOR.read_text(encoding="utf-8"))
        if time.time() - float(s.get("desde", 0)) < 90 * 60 and pid_vivo(int(s.get("pid", 0))):
            return s
    except Exception:  # noqa: BLE001
        pass
    return None


def esperar_gestor() -> None:
    s = gestor_atualizando()
    if not s:
        return
    registrar(f"aguardando o GESTOR TITULOS atualizar primeiro (prioridade; atualizando desde {s.get('em', '?')})")
    t0 = time.time()
    while time.time() - t0 < ESPERA_GESTOR_MAX_S and gestor_atualizando():
        time.sleep(15)
    minutos = int(time.time() - t0) // 60
    if gestor_atualizando():
        registrar(f"o GESTOR TITULOS passou de {ESPERA_GESTOR_MAX_S // 60} min -- sigo assim mesmo")
    else:
        registrar(f"GESTOR TITULOS terminou -- seguindo (esperei {minutos} min)")


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--status", action="store_true", help="so diz o que faria")
    args = ap.parse_args()

    if args.status:
        pode, motivo, info = situacao()
        print(("VAI RODAR: " if pode else "NAO RODA: ") + motivo)
        return 0

    if not pegar_vez():
        return 0
    try:
        return passada()
    finally:
        soltar_vez()


def assinatura_itau() -> str:
    """Detecta uma nova posição ou remessa mesmo quando o painel aguarda SC7/SF1."""
    raiz = raiz_lucas()
    pasta = raiz / "ARQUIVOS BOLETOS DDA ITAU"
    entradas = [p for p in pasta.iterdir() if p.suffix.lower() in {".ret", ".cnab", ".txt", ".csv"}]
    entradas.extend(bases_genericos() / nome for nome in
                    ("SE2 - POSIÇÃO DIARIA.xlsx", "FORNECEDORES SA2.xlsx"))
    resumo = hashlib.sha256(agora().date().isoformat().encode())
    for p in sorted(entradas):
        st = p.stat()
        resumo.update(f"{p.name}|{st.st_size}|{st.st_mtime_ns}\n".encode())
    return resumo.hexdigest()


def passada() -> int:
    copiados_dda = importar_dda_downloads()
    esperar_gestor()          # 09/12/2026: o GESTOR TITULOS atualiza primeiro (prioridade); as bases sao olhadas depois dele
    pode, motivo, info = situacao()
    estado = ler_estado()

    assinatura = assinatura_itau()
    if not pode:
        if assinatura != estado.get("assinatura_itau") and not rodada_em_andamento():
            codigo = rodar_itau()
            if codigo:
                registrar(f"Conferência Itaú pendente; nova tentativa na próxima passada ({codigo}).")
                return codigo
            estado["assinatura_itau"] = assinatura
            gravar_estado(estado)
        # Rodada manual: marca como feita para nao voltar a perguntar o dia todo.
        if "manual" in info:
            estado["ultima_ok_inicio"] = info["manual"]
            gravar_estado(estado)
        # So escreve no log quando a situacao muda: 80 linhas iguais por dia ninguem le.
        if estado.get("ultimo_motivo") != motivo:
            estado["ultimo_motivo"] = motivo
            gravar_estado(estado)
            registrar("aguardando: " + motivo)
        return 0

    # TRAVA (22/10/2026): em 22/10 uma rodada pedida a mao (11:48) ainda corria
    # quando a SC7 do dia chegou e o Agendador disparou a sua (12:00) por cima --
    # duas ATUALIZAR_PAINEL.cmd ao mesmo tempo, e uma morreu no meio. Antes de
    # comecar, procura qualquer rodada viva (cmd do painel, associador ou
    # gerador) e, se houver, so registra e espera a proxima passada.
    viva = rodada_em_andamento()
    if viva:
        msg = f"outra rodada ja esta em andamento ({viva}); espero ela terminar"
        # 08/12/2026 ("GERE A NOTIFICACAO PARA INFORMAR QUE IRA ATUALIZAR QUANDO IDENTIFICAR EU SALVAR"): o DDA que ele acabou de salvar
        if copiados_dda:
            avisar_na_tela({
                "status": "rodando",
                "titulo": "DDA DO ITAÚ IDENTIFICADO",
                "linhas": [["Salvo em", f"{agora():%d/%m/%Y às %H:%M}"],
                           ["", f"{len(copiados_dda)} arquivo(s) novo(s): " + ", ".join(copiados_dda) + "."],
                           ["", "Já tem uma atualização rodando: atualizo o painel de boletos com este DDA assim que ela terminar. Aviso no fim."]],
                "detalhes": str(LOG),
            })
        if estado.get("ultimo_motivo") != msg:
            estado["ultimo_motivo"] = msg
            gravar_estado(estado)
            registrar("aguardando: " + msg)
        return 0

    inicio = agora()
    # o DDA que ESTA rodada le (foto do inicio): DDA salvo durante a rodada fica para a proxima (regra D)
    try:
        info.setdefault("dda", assinatura_dda()[0])
    except Exception:  # noqa: BLE001
        pass
    estado["ultimo_motivo"] = "rodando"
    estado["rodando_desde"] = inicio.isoformat(timespec="seconds")
    gravar_estado(estado)
    registrar("DISPARANDO ATUALIZAR_PAINEL.cmd -- " + motivo)
    LOG_RODADAS.mkdir(parents=True, exist_ok=True)
    if info.get("dda_txt"):
        # 08/12/2026 ("GERE A NOTIFICACAO ... QUANDO IDENTIFICAR EU SALVAR, IGUAL ESSES"): o DDA salvo por ele disparou a rodada
        avisar_na_tela({
            "status": "rodando",
            "titulo": "ATUALIZANDO PAINEL DE BOLETOS",
            "linhas": [["", f"Começou em {inicio:%d/%m/%Y às %H:%M}"],
                       ["", "DDA DO ITAÚ IDENTIFICADO: " + info["dda_txt"]
                        + (" (" + ", ".join(copiados_dda) + ")" if copiados_dda else "") + "."],
                       ["", "Leio os boletos vencidos e a vencer, associo às NFs, atualizo o painel e publico. Aviso no fim."]],
            "detalhes": str(LOG),
        })
    else:
        avisar_na_tela({
            "status": "rodando",
            "titulo": "PAINEL ANÁLISE DE BOLETOS ATUALIZANDO...",
            "linhas": [["Começou", f"{inicio:%d/%m/%Y às %H:%M}"],
                       ["", "Roda sem janela (Itaú, associação, painel, alertas e publicação)."],
                       ["", "Ao terminar aparece CONCLUÍDO ou ERRO aqui."]],
            "detalhes": str(LOG),
        })

    t0 = time.monotonic()
    codigo = rodar_painel()
    dur = int(time.monotonic() - t0)
    dur_txt = f"{dur // 60} min {dur % 60:02d} s"

    estado = ler_estado()
    estado.pop("rodando_desde", None)
    hoje = inicio.date().isoformat()
    linhas = [
        [n, f"{hhmm(datetime.fromisoformat(d))} · "
            + ("dados novos" if n in info.get("novas", []) else "sem alteração")]
        for n, d in (info.get("bases") or {}).items()
    ]
    if codigo == 0:
        estado["ultima_ok_inicio"] = inicio.isoformat(timespec="seconds")
        estado["assinatura_itau"] = assinatura
        estado["ultima_ok_bases"] = info.get("bases")
        if info.get("dados"):
            estado["ultima_ok_dados"] = info.get("dados")
        try:
            if info.get("dda") is not None:
                estado["ultima_ok_dda"] = info["dda"]
        except Exception:  # noqa: BLE001
            pass
        estado["falhas"] = {}
        estado["ultimo_motivo"] = "concluido"
        gravar_estado(estado)
        registrar(f"CONCLUIDO em {dur_txt}.")
        atualizar_acomp()
        durante = mudaram_durante(info)
        if durante:
            registrar(f"VERIFICACAO: {', '.join(durante)} mudou durante a rodada -- a proxima passada roda de novo com a mais recente")
            conferencia = f"{', '.join(durante)} NOVA chegou durante a rodada: atualizo de novo em seguida"
        else:
            registrar("VERIFICACAO: o painel saiu com as bases mais recentes (nenhuma mudou durante a rodada)")
            conferencia = "painel com as bases mais recentes"
        avisar_na_tela({
            "status": "ok",
            "titulo": "PAINEL ANÁLISE DE BOLETOS ATUALIZADO",
            "linhas": [
                ["Atualizado em", f"{agora():%d/%m/%Y às %H:%M} ({dur_txt})"],
            ] + linhas + ([["DDA ITAÚ", "NOVO: " + info["dda_txt"] + " (vencidos e a vencer)"]] if info.get("dda_txt") else [])
              + [["ITAÚ RET", "importado antes do painel"], ["CONFERÊNCIA", conferencia]],
        })
    else:
        falhas = estado.setdefault("falhas", {})
        falhas[hoje] = falhas.get(hoje, 0) + 1
        estado["ultimo_motivo"] = f"erro {codigo}"
        gravar_estado(estado)
        n = falhas[hoje]
        resto = (
            f"Vou tentar de novo em 10 min ({n} de {TENTATIVAS})."
            if n < TENTATIVAS
            else "Parei de tentar hoje. Rode o ATUALIZAR_PAINEL.cmd a mao para ver o erro."
        )
        # 0xC000013A = STATUS_CONTROL_C_EXIT: alguem fechou a janela (ou Ctrl+C)
        if codigo in (3221225786, -1073741510):
            resto = "A janela foi FECHADA antes de terminar. " + resto
        # 124 = o gatilho cortou a etapa por prazo (rodar_cmd), nao erro do script
        elif codigo == 124:
            resto = f"Passou do prazo de {PRAZO_RODADA_S // 60} min e foi interrompida. " + resto
        registrar(f"TERMINOU COM ERRO (codigo {codigo}) em {dur_txt}. {resto}")
        avisar_na_tela({
            "status": "erro",
            "detalhes": str(getattr(rodar_cmd, "ultimo_log", LOG)),
            "titulo": "PAINEL ANÁLISE DE BOLETOS NÃO FOI ATUALIZADO",
            "linhas": [
                ["Erro", f"código {codigo} às {agora():%H:%M} ({dur_txt})"],
                ["", resto],
            ],
        })
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as e:  # nunca morrer calado dentro do Agendador
        registrar(f"FALHA DO GATILHO: {type(e).__name__}: {e}")
        raise
