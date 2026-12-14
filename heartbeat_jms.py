"""Heartbeat do token JMS rodando na nuvem (GitHub Actions, a cada ~10 min).

O token do JMS morre depois de ~30 min sem uso. Antes o keepalive na nuvem
era cron-job.org -> Render (/api/heartbeat-jms), mas essa rota no Render
passou a travar (>120s sem resposta, visto em 14/12/2026) e o cron-job.org
desiste em ~30s -- então quem segurava o token era só o heartbeat local do
PC. Com o PC desligado no fim de semana (12-14/12) o token morreu e todas
as automações falharam.

Aqui a chamada vai direto pro JMS, sem depender do Render nem do PC.
Faz uma consulta leve com cada token (mesmas chamadas do
Automacao_JMS/heartbeat_token.py e do TELAS/heartbeat.py do painel), o que
renova a sessão. Sai com erro (run vermelho + e-mail do GitHub) se algum
token estiver expirado.
"""
import os
import sys

import requests

URL_LISTA_EXPORT = "https://gw.jtjms-br.com/networkmanagement/ft/ftExport/pageBalance"
URL_TAXA_COLETA = (
    "https://gw.jtjms-br.com/businessindicator/bigdataReport/detailDir/"
    "datacabin/composite_waybill/timely_collection_rate_collect_network"
)


def checar_token_principal(token: str, operator_code: str) -> str:
    resp = requests.get(
        URL_LISTA_EXPORT,
        headers={"authToken": token, "accept": "application/json, text/plain, */*"},
        params={"current": 1, "size": 1, "total": 0, "operatorCode": operator_code, "jobName": ""},
        timeout=20,
    )
    return _status(resp)


def checar_token_indicadores(token: str) -> str:
    resp = requests.post(
        URL_TAXA_COLETA,
        headers={
            "authToken": token,
            "accept": "application/json, text/plain, */*",
            "content-type": "application/json;charset=UTF-8",
            "lang": "PT",
            "langType": "PT",
            "routeName": "CollectTimelyRate",
        },
        json={
            "current": 1, "size": 1,
            "startTime": "2026-01-01 00:00:00", "endTime": "2026-01-01 23:59:59",
            "timeType": "1", "typeId": 0, "countryId": "1",
        },
        timeout=20,
    )
    return _status(resp)


def _status(resp: requests.Response) -> str:
    if resp.status_code in (401, 403):
        return "expirado"
    resp.raise_for_status()
    return "vivo"


def main() -> int:
    falhou = False
    checagens = []
    principal = os.environ.get("JMS_TOKEN", "").strip()
    operator_code = os.environ.get("JMS_OPERATOR_CODE", "").strip()
    indicadores = os.environ.get("JMS_TOKEN_INDICADORES", "").strip()

    if principal and operator_code:
        checagens.append(("JMS_TOKEN", lambda: checar_token_principal(principal, operator_code)))
    else:
        print("JMS_TOKEN/JMS_OPERATOR_CODE não configurados -- pulando.")
    if indicadores:
        checagens.append(("JMS_TOKEN_INDICADORES", lambda: checar_token_indicadores(indicadores)))
    else:
        print("JMS_TOKEN_INDICADORES não configurado -- pulando.")

    for nome, checar in checagens:
        try:
            status = checar()
        except requests.RequestException as e:
            status = f"erro de rede ({type(e).__name__})"
        print(f"{nome}: {status}")
        if status != "vivo":
            falhou = True

    if falhou:
        print("::error::Token JMS expirado ou inacessível -- relogar no portal e trocar o token "
              "(.env locais, secrets do GitHub e env do Render).")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
