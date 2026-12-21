"""Heartbeat do token JMS rodando na nuvem (GitHub Actions).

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

Modo --loop (21/12/2026): o cron */10 do GitHub na prática só disparava a
cada 3-6 h (o GitHub atrasa/descarta schedules frequentes), então não
segurava a janela de 30 min -- o token morreu na madrugada de 21/12. Agora
cada run fica ~5h50 pingando a cada 8 min e, perto do fim, dispara a
próxima (workflow_dispatch com o GITHUB_TOKEN é permitido), com sobreposição.
O schedule fica de reserva: se já existe uma corrente viva, ele só pinga
uma vez e sai; se não existe, vira o início de uma corrente nova.
"""
import os
import sys
import time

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


INTERVALO_S = 8 * 60          # ping a cada 8 min (token morre com ~30 min sem uso)
DURACAO_S = 5 * 3600 + 50 * 60  # run vive ~5h50 (limite do job no GitHub = 6h)
PASSA_BASTAO_S = 5 * 3600 + 30 * 60  # aos 5h30 dispara o próximo run (sobreposição de ~20 min)
WORKFLOW = "heartbeat-jms.yml"
if os.environ.get("HB_MINUTOS", "").strip():   # teste manual: run curto que passa o bastão pra um run normal
    DURACAO_S = int(os.environ["HB_MINUTOS"]) * 60
    PASSA_BASTAO_S = max(60, DURACAO_S - 120)
    INTERVALO_S = 60


def _gh(metodo: str, caminho: str, **kw) -> requests.Response:
    repo = os.environ["GITHUB_REPOSITORY"]
    resp = requests.request(
        metodo, f"https://api.github.com/repos/{repo}{caminho}",
        headers={"Authorization": f"Bearer {os.environ['GITHUB_TOKEN']}",
                 "Accept": "application/vnd.github+json"},
        timeout=30, **kw)
    resp.raise_for_status()
    return resp


def outra_corrente_viva() -> bool:
    """True se já existe outro run deste workflow rodando (que não seja o pai
    que me disparou). Desempate: só cede pra um run MAIS ANTIGO, assim dois
    runs que se veem ao mesmo tempo não saem os dois."""
    eu = int(os.environ["GITHUB_RUN_ID"])
    pai = int(os.environ.get("RUN_PAI") or 0)
    outros = []
    for status in ("in_progress", "queued"):
        runs = _gh("GET", f"/actions/workflows/{WORKFLOW}/runs",
                   params={"status": status, "per_page": 50}).json().get("workflow_runs", [])
        outros += [r["id"] for r in runs if r["id"] not in (eu, pai)]
    return any(i < eu for i in outros)


def passar_bastao() -> None:
    _gh("POST", f"/actions/workflows/{WORKFLOW}/dispatches",
        json={"ref": os.environ.get("GITHUB_REF_NAME", "master"),
              "inputs": {"pai": os.environ["GITHUB_RUN_ID"]}})
    print("Próximo run disparado (passagem de bastão).", flush=True)


def loop() -> int:
    try:
        viva = outra_corrente_viva()
    except (requests.RequestException, KeyError) as e:
        print(f"::warning::Não consegui listar os runs ({e}); sigo como corrente nova.")
        viva = False
    if viva:
        print("Já existe uma corrente de heartbeat viva -- só um ping e saio.")
        return 1 if main() else 0
    inicio = time.time()
    passou = False
    erros_seguidos = 0
    while True:
        rc = main()
        if rc == 2:                      # token expirado: para tudo (run vermelho)
            return 1
        erros_seguidos = erros_seguidos + 1 if rc else 0
        if erros_seguidos >= 3:          # 3 falhas de rede seguidas (~24 min): avisa
            print("::error::3 falhas seguidas falando com o JMS.")
            return 1
        decorrido = time.time() - inicio
        if not passou and decorrido >= PASSA_BASTAO_S:
            try:
                passar_bastao(); passou = True
            except requests.RequestException as e:
                print(f"::warning::Falha ao disparar o próximo run: {e}")
        if decorrido + INTERVALO_S > DURACAO_S:
            if not passou:               # última tentativa antes de sair
                try:
                    passar_bastao()
                except requests.RequestException as e:
                    print(f"::error::Não consegui disparar o próximo run: {e}")
                    return 1
            return 0
        time.sleep(INTERVALO_S)


def main() -> int:
    """Uma rodada de checagem. 0 = ok, 1 = erro de rede, 2 = token expirado."""
    falhou = False
    expirado = False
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
        print(f"{time.strftime('%H:%M:%S')} {nome}: {status}", flush=True)
        if status == "expirado":
            expirado = True
        elif status != "vivo":
            falhou = True

    if expirado:
        print("::error::Token JMS expirado -- relogar no portal e trocar o token "
              "(.env locais, secrets do GitHub e env do Render).")
        return 2
    if falhou:
        print("::warning::Erro de rede falando com o JMS (tento de novo na próxima rodada).")
        return 1
    return 0


if __name__ == "__main__":
    if "--loop" in sys.argv:
        sys.exit(loop())
    sys.exit(1 if main() else 0)
