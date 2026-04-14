"""
Monitor de Vagas — Rafael Basilio
Posicionamento: Analista de Planejamento e Gestão | Processos · Projetos · Dados | Remoto
Fontes: Gupy + Vagas.com.br + WeWorkRemotely + Remotive + Google News (militares)
Filtro carreira: apenas vagas remotas/home office
Filtro militares: Aeronáutica, Exército, Marinha — temporários e CFO/CFST (via Google News RSS)
"""

import sys
import io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

import requests
import json
import os
import re
import webbrowser
import time
from datetime import datetime, timedelta, timezone
from bs4 import BeautifulSoup

# ── Configuracoes ──────────────────────────────────────────────────────────────

# Keywords para fontes BR (Gupy + Vagas.com.br)
KEYWORDS_PT = [
    # Analista — alvo principal
    "analista de planejamento",
    "analista de gestao",
    "analista de processos",
    "analista de projetos",
    "analista de dados",
    "business analyst",
    "planning analyst",
    # Telemarketing home office — alvo de curto prazo
    "operador de telemarketing",
    "atendente de telemarketing",
    "operador de atendimento",
    "analista de atendimento",
    "representante de atendimento",
]

# Termos que o titulo deve conter para ser considerado relevante (fontes EN)
TITULO_OK = [
    "planning analyst", "planner", "plan analyst",
    "business analyst",
    "operations analyst", "ops analyst",
    "process analyst", "process improvement",
    "project analyst",
    "data analyst",
    "fp&a", "fpna",
    "management analyst", "strategy analyst", "strategic analyst",
    "pmo analyst",
]

ARQUIVO_HISTORICO = os.path.join(os.path.dirname(__file__), "vagas_vistas.json")


def _notificar_windows(titulo: str, msg: str) -> None:
    """Exibe balão de notificação nativo do Windows (sem dependências extras)."""
    import subprocess
    ps = f"""
Add-Type -AssemblyName System.Windows.Forms
$n = New-Object System.Windows.Forms.NotifyIcon
$n.Icon = [System.Drawing.SystemIcons]::Information
$n.Visible = $true
$n.BalloonTipTitle = '{titulo}'
$n.BalloonTipText  = '{msg}'
$n.ShowBalloonTip(6000)
Start-Sleep -Milliseconds 6500
$n.Dispose()
"""
    subprocess.Popen(
        ["powershell", "-WindowStyle", "Hidden", "-Command", ps],
        creationflags=0x08000000,  # CREATE_NO_WINDOW
    )

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120.0.0.0 Safari/537.36",
    "Accept-Language": "pt-BR,pt;q=0.9,en;q=0.8",
}


def titulo_relevante(titulo):
    t = titulo.lower()
    return any(kw in t for kw in TITULO_OK)


def is_remote(local_str):
    l = local_str.lower()
    return "home office" in l or "remoto" in l or "remote" in l or "100%" in l


# ── Gupy ───────────────────────────────────────────────────────────────────────

def buscar_gupy(keyword):
    try:
        resp = requests.get(
            "https://portal.api.gupy.io/api/job",
            params={"name": keyword, "isRemoteWork": "true", "limit": 20},
            headers=HEADERS,
            timeout=10,
        )
        resp.raise_for_status()
        cutoff = datetime.now(timezone.utc) - timedelta(days=90)
        vagas = []
        for job in resp.json().get("data", []):
            pub = (job.get("publishedDate") or "")[:10]
            if pub:
                try:
                    if datetime.fromisoformat(pub).replace(tzinfo=timezone.utc) < cutoff:
                        continue
                except ValueError:
                    pass
            vagas.append({
                "id": f"gupy_{job.get('id', '')}",
                "titulo": job.get("name", "").strip(),
                "empresa": job.get("careerPageName", "").strip(),
                "local": "Remoto",
                "data": (job.get("publishedDate") or "")[:10],
                "link": job.get("jobUrl", ""),
                "fonte": "Gupy",
            })
        return vagas
    except Exception as e:
        print(f"  [Gupy] Erro em '{keyword}': {e}")
        return []


# ── Vagas.com.br ───────────────────────────────────────────────────────────────

def buscar_vagas_com_br(keyword):
    slug = keyword.lower().replace(" ", "-")
    url = f"https://www.vagas.com.br/vagas-de-{slug}"
    try:
        resp = requests.get(url, headers=HEADERS, timeout=10)
        if resp.status_code != 200:
            return []
        soup = BeautifulSoup(resp.text, "html.parser")
        vagas = []
        for item in soup.select("li.vaga")[:20]:
            link_tag = item.select_one("a.link-detalhes-vaga")
            if not link_tag:
                continue
            href = link_tag.get("href", "")
            vid = re.search(r"/vagas/(v\d+)/", href)
            vaga_id = vid.group(1) if vid else href.split("/")[-1]
            titulo = link_tag.text.strip()
            empresa_tag = item.select_one("span.emporegador") or item.select_one("[class*=empresa]")
            empresa = empresa_tag.text.strip() if empresa_tag else ""
            local_tag = item.select_one("span.vaga-local") or item.select_one("[class*=local]")
            local_raw = re.sub(r'\s+', ' ', local_tag.text).strip() if local_tag else ""
            # Filtro remoto — ignora vagas presenciais
            if not is_remote(local_raw):
                continue
            # Limpa campo local
            local = local_raw.split("A empresa")[0].strip().rstrip("/").strip()
            vagas.append({
                "id": f"vagas_{vaga_id}",
                "titulo": titulo,
                "empresa": empresa,
                "local": local or "Home Office",
                "data": "",
                "link": "https://www.vagas.com.br" + href if href.startswith("/") else href,
                "fonte": "Vagas.com.br",
            })
        return vagas
    except Exception as e:
        print(f"  [Vagas.com.br] Erro em '{keyword}': {e}")
        return []


# ── We Work Remotely ───────────────────────────────────────────────────────────

def buscar_weworkremotely():
    """
    RSS público do We Work Remotely — links gratuitos direto para as vagas.
    Sem paywall, sem assinatura.
    """
    import xml.etree.ElementTree as ET

    feeds = [
        "https://weworkremotely.com/remote-jobs.rss",
        "https://weworkremotely.com/categories/remote-management-and-finance-jobs.rss",
    ]
    ids_vistos: set = set()
    vagas = []
    cutoff = datetime.now(timezone.utc) - timedelta(days=60)

    for feed_url in feeds:
        try:
            resp = requests.get(feed_url, headers=HEADERS, timeout=15)
            if resp.status_code != 200:
                continue
            root = ET.fromstring(resp.content)
            for item in root.iter("item"):
                titulo = (item.findtext("title") or "").strip()
                link   = (item.findtext("link")  or "").strip()
                if not titulo or not link:
                    continue
                if not titulo_relevante(titulo):
                    continue
                # Filtro de data
                pub_str = item.findtext("pubDate") or ""
                if pub_str:
                    try:
                        from email.utils import parsedate_to_datetime
                        pub = parsedate_to_datetime(pub_str)
                        if pub.replace(tzinfo=timezone.utc) < cutoff:
                            continue
                    except Exception:
                        pass
                jid = f"wwr_{re.sub(r'[^a-z0-9]', '_', titulo.lower())[:50]}"
                if jid in ids_vistos:
                    continue
                ids_vistos.add(jid)
                data_iso = ""
                try:
                    from email.utils import parsedate_to_datetime
                    data_iso = parsedate_to_datetime(pub_str).strftime("%Y-%m-%d")
                except Exception:
                    pass
                # Extrai empresa do título (formato WWR: "Empresa: Cargo")
                empresa, titulo_limpo = (titulo.split(":", 1) + [""])[:2]
                vagas.append({
                    "id": jid,
                    "titulo": titulo_limpo.strip() or titulo,
                    "empresa": empresa.strip(),
                    "local": "Remote",
                    "data": data_iso,
                    "link": link,
                    "fonte": "WeWorkRemotely",
                })
        except Exception as e:
            print(f"  [WeWorkRemotely] Erro: {e}")

    return vagas


# ── Remotive ───────────────────────────────────────────────────────────────────

def buscar_remotive():
    vagas = []
    cutoff = datetime.now(timezone.utc) - timedelta(days=60)
    categorias = ["business", "management-finance"]

    for cat in categorias:
        try:
            resp = requests.get(
                "https://remotive.com/api/remote-jobs",
                params={"category": cat, "limit": 50},
                headers=HEADERS,
                timeout=15,
            )
            if resp.status_code != 200:
                continue
            for job in resp.json().get("jobs", []):
                titulo = job.get("title", "")
                if not titulo_relevante(titulo):
                    continue
                pub_str = job.get("publication_date", "")
                if pub_str:
                    try:
                        pub = datetime.fromisoformat(pub_str.replace("Z", "+00:00"))
                        if pub.tzinfo is None:
                            pub = pub.replace(tzinfo=timezone.utc)
                        if pub < cutoff:
                            continue
                    except ValueError:
                        pass
                vagas.append({
                    "id": f"remotive_{job.get('id', '')}",
                    "titulo": titulo,
                    "empresa": job.get("company_name", ""),
                    "local": "Remote",
                    "data": pub_str[:10],
                    "link": job.get("url", ""),
                    "fonte": "Remotive",
                })
        except Exception as e:
            print(f"  [Remotive] Erro categoria '{cat}': {e}")

    return vagas


# ── Militares Temporários ─────────────────────────────────────────────────────

# Páginas fixas do militarestemporarios.com.br — uma por processo seletivo
PAGINAS_MILITARES = [
    ("Marinha — Oficial Temporário (RM2)",   "https://www.militarestemporarios.com.br/marinha/rm2-oficial/"),
    ("Marinha — Praça Temporária (RM2)",     "https://www.militarestemporarios.com.br/marinha/rm2-pracas/"),
    ("Aeronáutica — QOCON (N. Superior)",    "https://www.militarestemporarios.com.br/aeronautica/qocon/"),
    ("Aeronáutica — QSCON (N. Técnico)",     "https://www.militarestemporarios.com.br/aeronautica/qscon/"),
    ("Aeronáutica — QCBCON (N. Fund.)",      "https://www.militarestemporarios.com.br/aeronautica/qcbcon/"),
    # Exército: foco na 1ª RM (Rio de Janeiro / Espírito Santo)
    ("Exército — 1ª RM (RJ/ES)",             "https://www.militarestemporarios.com.br/exercito/1rm/"),
]


def _data_limite_inscricao(texto: str):
    """
    Extrai a data mais recente mencionada no texto.
    Reconhece DD/MM/YYYY, DD/MM/YY e 'DD de Mês de YYYY'.
    Usada para detectar se um processo seletivo ainda está aberto.
    """
    from datetime import datetime as _dt
    MESES_EXT = {
        "janeiro":1,"fevereiro":2,"março":3,"marco":3,"abril":4,
        "maio":5,"junho":6,"julho":7,"agosto":8,"setembro":9,
        "outubro":10,"novembro":11,"dezembro":12,
    }
    mais_recente = None

    # Formato numérico: DD/MM/YYYY ou DD-MM-YYYY
    for m in re.finditer(r'\b(\d{1,2})[/\-](\d{1,2})[/\-](\d{2,4})\b', texto):
        try:
            dia, mes, ano = int(m.group(1)), int(m.group(2)), int(m.group(3))
            if ano < 100:
                ano += 2000
            dt = _dt(ano, mes, dia)
            if mais_recente is None or dt > mais_recente:
                mais_recente = dt
        except ValueError:
            pass

    # Formato por extenso: "08 de janeiro de 2026" ou "8 de janeiro, 2026"
    for m in re.finditer(r'\b(\d{1,2})\s+de\s+(\w+)[,\s]+(?:de\s+)?(\d{4})\b', texto.lower()):
        try:
            dia, mes_str, ano = int(m.group(1)), m.group(2).strip(), int(m.group(3))
            mes = MESES_EXT.get(mes_str)
            if not mes:
                continue
            dt = _dt(ano, mes, dia)
            if mais_recente is None or dt > mais_recente:
                mais_recente = dt
        except ValueError:
            pass

    return mais_recente


def buscar_militarestemporarios():
    """
    Scrapa militarestemporarios.com.br — site estático especializado em
    processos seletivos das Forças Armadas (Marinha, Aeronáutica, Exército).
    Filtra processos cujo prazo de inscrição já encerrou.
    """
    from datetime import datetime as _dt
    hoje = _dt.now()
    # Tolerância: mostra processos encerrados há no máximo 7 dias
    limite_encerrado = hoje - timedelta(days=7)

    meses = {"Janeiro":"01","Fevereiro":"02","Março":"03","Abril":"04",
             "Maio":"05","Junho":"06","Julho":"07","Agosto":"08",
             "Setembro":"09","Outubro":"10","Novembro":"11","Dezembro":"12"}
    vagas = []

    for nome_pagina, url in PAGINAS_MILITARES:
        try:
            resp = requests.get(url, headers=HEADERS, timeout=15)
            if resp.status_code != 200:
                continue
            soup = BeautifulSoup(resp.content, "lxml")
            main = soup.select_one("div.container.my-5")
            if not main:
                continue

            texto_pagina = main.get_text(" ", strip=True)

            # Filtra processos encerrados: a data mais recente no texto está no passado
            data_limite = _data_limite_inscricao(texto_pagina)
            if data_limite and data_limite < limite_encerrado:
                print(f"  [MilitaresTemporarios] {nome_pagina}: encerrado em {data_limite.strftime('%d/%m/%Y')} — ignorando")
                continue

            # Título
            h1 = main.select_one("h1")
            titulo = h1.get_text(" ", strip=True) if h1 else nome_pagina

            # Data de postagem (para exibição)
            data_tag = main.select_one("p.highlight-time strong")
            data_raw = data_tag.get_text(strip=True) if data_tag else ""
            data_iso = ""
            m = re.search(r"(\d{1,2}) de (\w+),? (\d{4})", data_raw)
            if m:
                dia, mes_str, ano = m.group(1).zfill(2), meses.get(m.group(2), "00"), m.group(3)
                data_iso = f"{ano}-{mes_str}-{dia}"

            # Status (h2)
            h2 = main.select_one("h2")
            status = h2.get_text(" ", strip=True) if h2 else ""

            # ID inclui a data limite para reaparecer quando o processo for renovado
            sufixo_data = data_limite.strftime("%Y%m%d") if data_limite else "sem_data"
            vid = re.sub(r"[^a-z0-9]", "_", titulo.lower())[:45]
            vagas.append({
                "id": f"mt_{vid}_{sufixo_data}",
                "titulo": titulo,
                "empresa": status[:80] if status else nome_pagina,
                "local": "Brasil",
                "data": data_iso,
                "link": url,
                "fonte": "MilitaresTemporarios.com.br",
            })
        except Exception as e:
            print(f"  [MilitaresTemporarios] Erro em '{nome_pagina}': {e}")

    return vagas


# Palavras que indicam concurso militar relevante (usado pelo Google News)
FORCAS_ALVO = [
    "aeronáutica", "aeronautica", "comaer",
    "exército", "exercito", "eb ",
    "marinha", "cn ", "quadro de",
    "força aérea", "forca aerea",
    "militar temporár", "militar temporar",
    "temporário", "temporario",
    "cfo ", "cfst", "cfsd",
    "sargento temporár", "cabo temporár",
    "oficial temporár", "estágio militar",
    # RJ — estaduais
    "cbmerj", "bombeiros rj", "corpo de bombeiros rj", "bombeiros militar rj",
    "pmerj", "polícia militar rj", "policia militar rj", "pm rj",
]


def _eh_militar_relevante(titulo: str) -> bool:
    t = titulo.lower()
    return any(kw in t for kw in FORCAS_ALVO)


def buscar_google_news_militares():
    """
    Busca editais de concursos militares temporários via Google News RSS.
    Retorna XML puro — sem JS, sempre atualizado, sem bloqueio.
    """
    import xml.etree.ElementTree as ET
    from urllib.parse import quote

    queries = [
        "concurso militar temporário aeronáutica exército marinha edital",
        "CFO CFST sargento temporário edital 2026",
        "processo seletivo temporário forças armadas 2026 vagas",
        "CBMERJ PMERJ temporário concurso processo seletivo 2026 Rio de Janeiro",
    ]
    ids_vistos: set = set()
    vagas = []
    cutoff = datetime.now(timezone.utc) - timedelta(days=60)

    for q in queries:
        url = f"https://news.google.com/rss/search?q={quote(q)}&hl=pt-BR&gl=BR&ceid=BR:pt-419"
        try:
            resp = requests.get(url, headers=HEADERS, timeout=15)
            if resp.status_code != 200:
                continue
            root = ET.fromstring(resp.content)
            for item in root.iter("item"):
                titulo = (item.findtext("title") or "").strip()
                link   = (item.findtext("link")  or "").strip()
                data   = (item.findtext("pubDate") or "")[:16]

                if not titulo or not link:
                    continue
                if not _eh_militar_relevante(titulo):
                    continue

                # Filtra por data
                if data:
                    try:
                        from email.utils import parsedate_to_datetime
                        pub = parsedate_to_datetime(item.findtext("pubDate") or "")
                        if pub.replace(tzinfo=timezone.utc) < cutoff:
                            continue
                    except Exception:
                        pass

                vid = re.sub(r"[^a-z0-9]", "_", titulo.lower())[:50]
                if vid in ids_vistos:
                    continue
                ids_vistos.add(vid)

                # Extrai data legível (pubDate está em RFC 2822)
                data_iso = ""
                try:
                    from email.utils import parsedate_to_datetime
                    data_iso = parsedate_to_datetime(item.findtext("pubDate") or "").strftime("%Y-%m-%d")
                except Exception:
                    pass

                vagas.append({
                    "id": f"gnews_mil_{vid}",
                    "titulo": titulo,
                    "empresa": "Forças Armadas",
                    "local": "Brasil",
                    "data": data_iso,
                    "link": link,
                    "fonte": "Google News",
                })
        except Exception as e:
            print(f"  [Google News Militares] Erro: {e}")

    return vagas




# ── Historico ──────────────────────────────────────────────────────────────────

def carregar_historico():
    if os.path.exists(ARQUIVO_HISTORICO):
        with open(ARQUIVO_HISTORICO, "r", encoding="utf-8") as f:
            return set(json.load(f))
    return set()


def salvar_historico(vistos):
    with open(ARQUIVO_HISTORICO, "w", encoding="utf-8") as f:
        json.dump(list(vistos), f, ensure_ascii=False, indent=2)


# ── Main ───────────────────────────────────────────────────────────────────────

def main():
    print("=" * 65)
    print("  MONITOR DE VAGAS -- Rafael Basilio")
    print(f"  {datetime.now().strftime('%d/%m/%Y %H:%M')}")
    print("  Fontes: Gupy | Vagas.com.br | WeWorkRemotely | Remotive")
    print("          MilitaresTemporarios.com.br | Google News")
    print("  Filtro carreira: Home Office / Remote apenas")
    print("  Filtro militares: Aeronáutica | Exército | Marinha")
    print("=" * 65)

    vistos = carregar_historico()
    novas = []
    ids_novos = set()

    # ── BR ──
    for keyword in KEYWORDS_PT:
        print(f"\n>> '{keyword}'")

        vagas_gupy = buscar_gupy(keyword)
        novas_gupy = [v for v in vagas_gupy if v["id"] not in vistos]
        print(f"   Gupy: {len(novas_gupy)} nova(s)" if novas_gupy else "   Gupy: sem novidade")
        novas.extend(novas_gupy)
        ids_novos.update(v["id"] for v in novas_gupy)

        vagas_vcbr = buscar_vagas_com_br(keyword)
        novas_vcbr = [v for v in vagas_vcbr if v["id"] not in vistos]
        print(f"   Vagas.com.br: {len(novas_vcbr)} nova(s)" if novas_vcbr else "   Vagas.com.br: sem novidade")
        novas.extend(novas_vcbr)
        ids_novos.update(v["id"] for v in novas_vcbr)

    # ── Militares Temporários ──
    print("\n>> Militares/Segurança Pública (Aeronáutica | Exército 1ªRM | Marinha | CBMERJ | PMERJ)")

    vagas_mt = buscar_militarestemporarios()
    novas_mt = [v for v in vagas_mt if v["id"] not in vistos]
    print(f"   MilitaresTemporarios.com.br: {len(novas_mt)} nova(s)" if novas_mt else "   MilitaresTemporarios.com.br: sem novidade")
    novas.extend(novas_mt)
    ids_novos.update(v["id"] for v in novas_mt)

    vagas_gnews = buscar_google_news_militares()
    novas_gnews = [v for v in vagas_gnews if v["id"] not in vistos]
    print(f"   Google News: {len(novas_gnews)} nova(s)" if novas_gnews else "   Google News: sem novidade")
    novas.extend(novas_gnews)
    ids_novos.update(v["id"] for v in novas_gnews)

    # ── Internacional ──
    print("\n>> Fontes internacionais (EN — Remote)")

    vagas_wwr = buscar_weworkremotely()
    novas_wwr = [v for v in vagas_wwr if v["id"] not in vistos]
    print(f"   WeWorkRemotely: {len(novas_wwr)} nova(s)" if novas_wwr else "   WeWorkRemotely: sem novidade")
    novas.extend(novas_wwr)
    ids_novos.update(v["id"] for v in novas_wwr)

    vagas_rem = buscar_remotive()
    novas_rem = [v for v in vagas_rem if v["id"] not in vistos]
    print(f"   Remotive: {len(novas_rem)} nova(s)" if novas_rem else "   Remotive: sem novidade")
    novas.extend(novas_rem)
    ids_novos.update(v["id"] for v in novas_rem)

    # ── Resultado ──
    print("\n" + "=" * 65)
    if novas:
        vistos_links = set()
        novas_unicas = []
        for v in novas:
            if v["link"] not in vistos_links:
                novas_unicas.append(v)
                vistos_links.add(v["link"])

        print(f"\n  {len(novas_unicas)} VAGA(S) NOVA(S) REMOTAS:\n")
        for i, v in enumerate(novas_unicas, 1):
            print(f"  {i}. [{v['fonte']}] {v['titulo']}")
            if v["empresa"]:
                print(f"     Empresa: {v['empresa']}")
            print(f"     Local:   {v['local']}")
            if v["data"]:
                print(f"     Data:    {v['data']}")
            print(f"     Link:    {v['link']}")
            print()
    else:
        print("\n  Nenhuma vaga nova desde a ultima vez.")

    vistos.update(ids_novos)
    salvar_historico(vistos)

    # Notificação Windows
    _notificar_windows(
        titulo="Monitor de Vagas",
        msg=f"{len(novas_unicas)} vaga(s) nova(s) encontrada(s)! Abrindo no navegador..." if novas_unicas
            else "Sem vagas novas hoje."
    )

    # Abre links no navegador
    if novas and novas_unicas:
        print(f"  Abrindo {len(novas_unicas)} vaga(s) no navegador...")
        for v in novas_unicas:
            if v["link"]:
                webbrowser.open(v["link"])
                time.sleep(0.5)  # evita abrir tudo ao mesmo tempo

    print(f"  Historico: {len(vistos)} vaga(s) registrada(s).")
    print()
    print("  Verificar manualmente (bloqueiam automacao):")
    print("  - linkedin.com/jobs -> 'business analyst' + Remote")
    print("  - catho.com.br -> 'analista planejamento' + Home Office")
    print("  Militares — verificar manualmente:")
    print("  - erecruit.mil.br           (Aeronáutica — oficial)")
    print("  - eb.mil.br/servico-militar (Exército — oficial)")
    print("  - marinha.mil.br/concursos  (Marinha — oficial)")
    print("=" * 65)


if __name__ == "__main__":
    main()
