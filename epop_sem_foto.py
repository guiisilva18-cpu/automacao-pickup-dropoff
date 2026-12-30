"""EPOP sem foto por base e motorista (pedido do Guilherme, 30/12/2026).

Busca direto no JMS o "Relatório de Monitoramento EPOP (Resumo)" -- o mesmo
export que ele baixa à mão -- pelo endpoint bus_epop_monitor_count com
groupByKey="shop" (1 linha por loja, com origem, motorista, quantidade
coletada e signaturePictureUrl) filtrado por pickNetworkCode de cada base
nossa. Regra da metodologia EPOP: só TikTok e TEMU D2D, exclui loja com
quantidade coletada 0; sem foto = signaturePictureUrl vazio.

Validado em 30/12 contra o export de 29/12: totais iguais (TikTok 3.615 x
3.612). As fotos continuam subindo ao longo do dia, então a quantidade sem
foto cai conforme a hora da consulta -- rodar de manhã bate com o export.

Uso:
  python epop_sem_foto.py                       mostra os cartões de D-1 (não envia nada)
  python epop_sem_foto.py --dia 2026-12-29      outro dia
  python epop_sem_foto.py --enviar --grupo epop manda no Feishu
     --grupo resumo  -> FEISHU_WEBHOOK_URL / FEISHU_KEYWORD (grupo do resumo da manhã)
     --grupo epop    -> FEISHU_WEBHOOK_EPOP_URL / FEISHU_WEBHOOK_EPOP_KEYWORD
     --grupo poc     -> webhook do grupo POC (bot_poc_grupo.py)

Também usado pelo Desktop\\Arquivos Soltos\\epop_sem_foto_dinamica.py (planilha
com tabela dinâmica + print por base): `buscar_lojas(dia)`.
"""
import argparse
import json
import logging
import os
import sys
import time
from collections import defaultdict
from datetime import date, timedelta
from pathlib import Path

import requests

sys.stdout.reconfigure(encoding="utf-8")

try:
    from dotenv import load_dotenv

    load_dotenv(Path(__file__).parent / ".env")
except ImportError:
    pass

from extrair_pickup import BASES_PICKUP, HEADERS, URL_EPOP, TokenExpiradoError  # noqa: E402

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
log = logging.getLogger(__name__)

ORIGENS = {"TikTok": "TikTok", "TEMU D2D": "TEMU"}
SEM_MOTORISTA = "(sem motorista)"


def _post(payload: dict) -> dict:
    headers = {**HEADERS, "authToken": os.environ["JMS_TOKEN_INDICADORES"]}
    for tentativa in range(3):
        try:
            resp = requests.post(URL_EPOP, headers=headers, json=payload, timeout=90)
            if resp.status_code in (401, 403):
                raise TokenExpiradoError("JMS_TOKEN_INDICADORES expirado ou sem sessão ativa.")
            resp.raise_for_status()
            j = resp.json()
            if j.get("code") != 1:
                raise RuntimeError(f"Erro no relatório EPOP: code={j.get('code')} msg={j.get('msg')}")
            return j.get("data") or {}
        except (requests.ConnectionError, requests.Timeout):
            if tentativa == 2:
                raise
            time.sleep(5)


def _codigos_bases(dia: str) -> dict[str, str]:
    """Nome da base -> pickNetworkCode, lido do próprio relatório (agrupado por base)."""
    d = _post({"current": 1, "size": 1000, "groupByKey": "network", "startTime": f"{dia} 00:00:00",
               "endTime": f"{dia} 23:59:59", "countryId": "1"})
    return {(r.get("pickNetworkName") or "").strip(): r["pickNetworkCode"] for r in d.get("records", [])
            if (r.get("pickNetworkName") or "").strip() in BASES_PICKUP}


def buscar_lojas(dia: str) -> list[dict]:
    """Todas as lojas TikTok/TEMU com coleta > 0 das nossas bases no dia (AAAA-MM-DD).
    Cada item: base, origem (TikTok/TEMU), motorista, id_seller, endereco, pacotes, com_foto."""
    lojas = []
    for base, codigo in sorted(_codigos_bases(dia).items()):
        regs, pagina = [], 1
        while True:
            d = _post({"current": pagina, "size": 1000, "groupByKey": "shop", "startTime": f"{dia} 00:00:00",
                       "endTime": f"{dia} 23:59:59", "countryId": "1", "pickNetworkCode": codigo})
            regs += d.get("records", [])
            if not d.get("records") or len(regs) >= d.get("total", 0) or pagina >= 30:
                break
            pagina += 1
        for r in regs:
            origem = ORIGENS.get(r.get("orderSourceName"))
            if not origem or not r.get("takenQty") or (r.get("pickNetworkName") or "").strip() != base:
                continue
            lojas.append({
                "base": base, "origem": origem,
                "motorista": (r.get("pickStaffName") or "").strip() or SEM_MOTORISTA,
                "id_seller": str(r.get("shopId") or ""), "endereco": (r.get("shopAddress") or "").strip(),
                "pacotes": int(r.get("takenQty") or 0), "com_foto": bool(r.get("signaturePictureUrl")),
            })
    return lojas


def resumir(lojas: list[dict]) -> dict:
    """{base: {"taxa": {origem: (feito, total, taxa%)}, "motoristas": [(nome, tiktok, temu, total, pacotes)],
    "sem_foto": n, "pacotes": n}} -- só bases com alguma loja sem foto, da que tem mais pra menos."""
    tot = defaultdict(lambda: defaultdict(lambda: [0, 0]))
    mot = defaultdict(lambda: defaultdict(lambda: [0, 0, 0]))
    for l in lojas:
        t = tot[l["base"]][l["origem"]]
        t[1] += 1
        if l["com_foto"]:
            t[0] += 1
            continue
        m = mot[l["base"]][l["motorista"]]
        m[0 if l["origem"] == "TikTok" else 1] += 1
        m[2] += l["pacotes"]
    out = {}
    for base, ms in mot.items():
        linhas = sorted(((n, v[0], v[1], v[0] + v[1], v[2]) for n, v in ms.items()), key=lambda x: (-x[3], -x[4]))
        out[base] = {
            "taxa": {o: (f, t, f / t * 100) for o, (f, t) in tot[base].items()},
            "motoristas": linhas, "sem_foto": sum(x[3] for x in linhas), "pacotes": sum(x[4] for x in linhas),
        }
    return dict(sorted(out.items(), key=lambda kv: -kv[1]["sem_foto"]))


def montar_cartoes(resumo: dict, dia: date, rodape: str) -> list[dict]:
    import bot_cards as bc
    import bot_regras as regras

    def pct(base, origem):
        x = resumo[base]["taxa"].get(origem)
        return bc.fmt_pct(x[2]) if x else "—"

    cartoes = []
    # 1) visão geral: uma linha por base
    total = sum(r["sem_foto"] for r in resumo.values())
    colunas = [("Base 基地", 3, "left"), ("Taxa TikTok", 2, "right"), ("Taxa TEMU", 2, "right"),
               ("Lojas sem foto 未拍照", 2, "right"), ("Motoristas", 2, "right")]
    rows = []
    for base, r in resumo.items():
        tk = r["taxa"].get("TikTok")
        bola = bc._com_bola(regras.faixa_poc(tk[2]), base) if tk else base
        rows.append([bola, pct(base, "TikTok"), pct(base, "TEMU"), f"**{bc.fmt_int(r['sem_foto'])}**",
                     str(len(r["motoristas"]))])
    cartoes += bc.cartoes_tabela(f"EPOP sem foto — {dia:%d/%m/%Y}", colunas, rows, rodape,
                                 topo=bc.kpis([("Lojas sem foto", bc.fmt_int(total)),
                                               ("Bases", str(len(resumo)))]),
                                 nota="Lojas coletadas sem comprovante EPOP (foto). 🟢 95%+ · 🟠 90–94,99% · 🔴 <90% (TikTok)")
    # 2) um cartão por base, por motorista
    colunas = [("Motorista 司机", 5, "left"), ("TikTok", 1.5, "right"), ("TEMU", 1.5, "right"),
               ("Lojas", 1.5, "right"), ("Pacotes", 2, "right")]
    for base, r in resumo.items():
        rows = [[n, bc.fmt_int(a), bc.fmt_int(b), f"**{bc.fmt_int(c)}**", bc.fmt_int(p)]
                for n, a, b, c, p in r["motoristas"]]
        rows.append(["**TOTAL**", f"**{bc.fmt_int(sum(x[1] for x in r['motoristas']))}**",
                     f"**{bc.fmt_int(sum(x[2] for x in r['motoristas']))}**",
                     f"**{bc.fmt_int(r['sem_foto'])}**", f"**{bc.fmt_int(r['pacotes'])}**"])
        cartoes += bc.cartoes_tabela(
            f"EPOP sem foto — {base} — {dia:%d/%m/%Y}", colunas, rows, rodape,
            topo=bc.kpis([("Taxa TikTok", pct(base, "TikTok")), ("Taxa TEMU", pct(base, "TEMU")),
                          ("Lojas sem foto", bc.fmt_int(r["sem_foto"])), ("Motoristas", str(len(r["motoristas"])))]))
    return cartoes


def _webhook(grupo: str):
    from feishu_api import Webhook

    if grupo == "resumo":
        return Webhook()
    if grupo == "epop":
        return Webhook(url=os.environ["FEISHU_WEBHOOK_EPOP_URL"], palavra=os.environ.get("FEISHU_WEBHOOK_EPOP_KEYWORD", ""))
    if grupo == "poc":
        import bot_poc_grupo

        return Webhook(url=bot_poc_grupo.WEBHOOK_URL, palavra=bot_poc_grupo.PALAVRA_CHAVE)
    raise SystemExit(f"grupo desconhecido: {grupo}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dia", help="AAAA-MM-DD (padrão: ontem)")
    ap.add_argument("--enviar", action="store_true", help="manda no Feishu (sem isso, só mostra)")
    ap.add_argument("--grupo", default="epop", choices=["resumo", "epop", "poc"])
    args = ap.parse_args()
    dia = date.fromisoformat(args.dia) if args.dia else date.today() - timedelta(days=1)

    lojas = buscar_lojas(dia.isoformat())
    resumo = resumir(lojas)
    log.info("%s: %d lojas TikTok/TEMU com coleta, %d sem foto em %d bases", dia, len(lojas),
             sum(r["sem_foto"] for r in resumo.values()), len(resumo))
    for base, r in resumo.items():
        tk = r["taxa"].get("TikTok")
        log.info("  %-18s %4d sem foto  TikTok %s", base, r["sem_foto"], f"{tk[2]:.2f}%" if tk else "—")
    if not resumo:
        log.info("Nenhuma loja sem foto -- nada a enviar.")
        return

    wh = _webhook(args.grupo) if args.enviar else None
    cartoes = montar_cartoes(resumo, dia, wh.rodape if wh else "Resumo automático")
    saida = Path(__file__).parent / "saida_bot"
    saida.mkdir(exist_ok=True)
    (saida / f"epop_sem_foto_{dia:%Y-%m-%d}.json").write_text(json.dumps(cartoes, ensure_ascii=False, indent=1), "utf-8")
    if not wh:
        log.info("%d cartões montados (saida_bot/epop_sem_foto_%s.json) -- NÃO enviados (use --enviar).", len(cartoes), dia)
        return
    for c in cartoes:
        wh.enviar_cartao(c)
        time.sleep(0.5)
    log.info("%d cartões enviados pro grupo %s.", len(cartoes), args.grupo)


if __name__ == "__main__":
    main()
