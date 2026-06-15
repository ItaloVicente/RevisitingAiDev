import os
import re
import time
import json
import requests
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
from datasets import load_dataset
from dotenv import load_dotenv

load_dotenv()

GITHUB_TOKEN = os.getenv("GITHUB_TOKEN")
if not GITHUB_TOKEN:
    raise ValueError("ERRO FATAL: GITHUB_TOKEN não encontrado. Verifique seu arquivo .env")

HEADERS = {"Authorization": f"token {GITHUB_TOKEN}"}
LOG_FILE = "AIDev_Detailed_Logs.txt"
EXCEL_FILE = "AIDev_Heuristics_Master.xlsx"
PLOT_FILE = "boxplot_agents_master.png"

JSON_FILES = {
    "Copilot": "copilot.json",
    "Claude": "claude_code.json",
    "Codex": "codex.json",
    "Devin": "devin.json",
    "Cursor": "cursor.json"
}


def write_to_log(text):
    """Escreve no arquivo de log instantaneamente para não perder dados."""
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(text + "\n")


def save_excel_continuously(excel_data):
    """Salva o Excel com os dados que estão na memória no momento."""
    has_any_data = any(len(data) > 0 for data in excel_data.values())
    if has_any_data:
        try:
            with pd.ExcelWriter(EXCEL_FILE) as writer:
                for agent, data in excel_data.items():
                    if data:
                        pd.DataFrame(data).to_excel(writer, sheet_name=agent, index=False)
        except Exception as e:
            print(f"\n[!] Falha ao salvar o Excel em tempo real: {e}")


def recreate_excel_from_txt_log(heuristics_keys):
    """Lê o arquivo .txt, extrai as PRs concluídas e reconstrói a estrutura do Excel."""
    excel_data = {agent: [] for agent in heuristics_keys}
    processed_prs = set()
    plot_data = []

    if not os.path.exists(LOG_FILE):
        return excel_data, processed_prs, plot_data

    print("\n[RECUPERAÇÃO] Lendo o arquivo AIDev_Detailed_Logs.txt para restaurar o progresso...")

    with open(LOG_FILE, 'r', encoding='utf-8') as f:
        content = f.read()

    # Divide o log em blocos, separando cada vez que uma PR começou a ser analisada
    blocks = re.split(r'\n(?=\[[A-Z]+\] Analisando PR #)', content)

    for block in blocks:
        # Extrai o Agente e o ID do BD
        header_match = re.search(r'\[([A-Z]+)\] Analisando PR #\d+ \(ID BD: (\d+)', block)
        if not header_match:
            continue

        agent_upper = header_match.group(1)
        pr_id = header_match.group(2)

        # Acha o nome correto do agente baseado nas chaves originais
        agent = next((k for k in heuristics_keys if k.upper() == agent_upper), None)
        if not agent:
            continue

        # Verifica se o bloco terminou de processar a PR (evita PRs cortadas pelo reboot)
        score_match = re.search(r'└─ PONTUAÇÃO FINAL DA PR: (\d+/\d+) \(([\d.]+%)\)', block)
        if not score_match:
            continue  # Se o PC desligou no meio da PR, ignora ela no log para refazer limpo

        # Monta a linha do Excel
        row_result = {"pr_id": pr_id}

        # Extrai os [SIM] ✓ ou [NÃO] ✗ de cada heurística usando Regex
        heuristics_matches = re.finditer(r'├─ \[([^\]]+)\].*?└─ Resultado\s*:\s*(\[SIM\] ✓|\[NÃO\] ✗)', block,
                                         re.DOTALL)
        for h_match in heuristics_matches:
            key = h_match.group(1)
            result_str = h_match.group(2)
            row_result[key] = '✓' if 'SIM' in result_str else '✗'

        # Adiciona a pontuação extraída
        score_fraction = score_match.group(1)
        agentic_percentage_str = score_match.group(2)

        row_result["score_fraction"] = score_fraction
        row_result["agentic_percentage"] = agentic_percentage_str

        # Registra na memória reconstruída
        excel_data[agent].append(row_result)
        processed_prs.add(pr_id)

        # Reconstrói os dados do gráfico
        pct_float = float(agentic_percentage_str.replace('%', ''))
        plot_data.append({"Agent": agent, "Agentic Score (%)": pct_float})

    print(f"[RECUPERAÇÃO] Sucesso! {len(processed_prs)} PRs foram resgatadas do .txt e montadas na memória.")
    return excel_data, processed_prs, plot_data


def api_request_with_retry(url, max_retries=5):
    retries = 0
    while retries < max_retries:
        time.sleep(0.75)
        try:
            r = requests.get(url, headers=HEADERS, timeout=10)

            if r.status_code == 403 and "X-RateLimit-Remaining" in r.headers and r.headers[
                "X-RateLimit-Remaining"] == "0":
                msg = "\n[!] Teto do Rate Limit atingido (5000/h). Script dormindo por 1 hora..."
                print(msg)
                write_to_log(msg)
                time.sleep(3600)
                continue

            if r.status_code == 200:
                return r.json()

            if r.status_code >= 500:
                retries += 1
                time.sleep(5)
                continue

            return None

        except requests.exceptions.RequestException as e:
            msg = f"\n[!] Falha de rede ({e.__class__.__name__}). Tentando novamente... ({retries + 1}/{max_retries})"
            print(msg)
            write_to_log(msg)
            time.sleep(5)
            retries += 1

    msg = f"\n[!] Falha definitiva ao acessar {url}. Pulando requisição."
    print(msg)
    write_to_log(msg)
    return None


def fetch_all_pr_context_from_api(owner, repo, pr_number):
    context = {"branch": "", "files": [], "pr_body": "", "commit_msgs": [], "authors": [], "emails": []}

    pr_url = f"https://api.github.com/repos/{owner}/{repo}/pulls/{pr_number}"
    pr_info = api_request_with_retry(pr_url)

    if not pr_info:
        return context

    context["branch"] = pr_info.get("head", {}).get("ref", "").lower()
    pr_body = str(pr_info.get("body", "")).lower()
    context["pr_body"] = pr_body

    co_authors_body = re.findall(r'(?i)co-authored-by:\s*([^<]+?)(?:\s*<([^>]+)>)?(?=\n|$)', pr_body)
    for match in co_authors_body:
        name = match[0].strip().lower()
        email = match[1].strip().lower() if len(match) > 1 else ""
        if name: context["authors"].append(name)
        if email: context["emails"].append(email)

    head_sha = pr_info.get("head", {}).get("sha", "")
    if head_sha:
        tree_url = f"https://api.github.com/repos/{owner}/{repo}/git/trees/{head_sha}?recursive=1"
        tree_info = api_request_with_retry(tree_url)
        if tree_info and "tree" in tree_info:
            context["files"] = [item["path"].lower() for item in tree_info["tree"]]

    commits_url = f"https://api.github.com/repos/{owner}/{repo}/pulls/{pr_number}/commits"
    commits_data = api_request_with_retry(commits_url)

    if commits_data:
        for c in commits_data:
            commit_obj = c.get("commit", {})
            msg = str(commit_obj.get("message", "")).lower()
            context["commit_msgs"].append(msg)

            co_authors_msg = re.findall(r'(?i)co-authored-by:\s*([^<]+?)(?:\s*<([^>]+)>)?(?=\n|$)', msg)
            for match in co_authors_msg:
                name = match[0].strip().lower()
                email = match[1].strip().lower() if len(match) > 1 else ""
                if name: context["authors"].append(name)
                if email: context["emails"].append(email)

            author = commit_obj.get("author", {})
            committer = commit_obj.get("committer", {})

            if author and author.get("name"): context["authors"].append(str(author.get("name")).lower())
            if committer and committer.get("name"): context["authors"].append(str(committer.get("name")).lower())
            if author and author.get("email"): context["emails"].append(str(author.get("email")).lower())
            if committer and committer.get("email"): context["emails"].append(str(committer.get("email")).lower())

    return context


def load_heuristics():
    heuristics = {}
    for agent, path in JSON_FILES.items():
        if os.path.exists(path):
            with open(path, 'r') as f:
                raw_json = json.load(f)[0]
                heuristics[agent] = {
                    k: [str(i).lower() for i in v] for k, v in raw_json.items()
                    if isinstance(v, list) and len(v) > 0 and k not in ["period_start", "period_end"]
                }
    return heuristics


def truncate_list(lst, limit=3):
    if not lst: return "[]"
    if len(lst) > limit: return str(lst[:limit]) + f" ... (+{len(lst) - limit} itens)"
    return str(lst)


def main():
    # Cria o arquivo de log só se não existir. Não sobreescreve.
    if not os.path.exists(LOG_FILE):
        open(LOG_FILE, "w", encoding="utf-8").close()

    heuristics = load_heuristics()

    # 0. A MÁGICA ACONTECE AQUI: Lê o .txt e remonta o Excel inteiro!
    excel_data, processed_prs, plot_data = recreate_excel_from_txt_log(heuristics.keys())

    # Já salva o Excel imediatamente para garantir que os dados resgatados virem arquivo
    if processed_prs:
        print("[RECUPERAÇÃO] Gerando o Excel com os dados resgatados do log...")
        save_excel_continuously(excel_data)

    print("\n1. Carregando tabelas do AIDev (Hugging Face)...")
    df_pr = load_dataset("hao-li/AIDev", "pull_request", split="train").to_pandas()
    df_commits = load_dataset("hao-li/AIDev", "pr_commits", split="train").to_pandas()
    df_timeline = load_dataset("hao-li/AIDev", "pr_timeline", split="train").to_pandas()

    print("2. Indexando dados do BD na memória...")
    commits_msgs_dict = df_commits.groupby('pr_id')['message'].apply(lambda x: [str(i).lower() for i in x]).to_dict()
    commits_authors_dict = df_commits.groupby('pr_id')['author'].apply(lambda x: [str(i).lower() for i in x]).to_dict()
    commits_committers_dict = df_commits.groupby('pr_id')['committer'].apply(
        lambda x: [str(i).lower() for i in x]).to_dict()
    labels_dict = df_timeline.groupby('pr_id')['label'].apply(lambda x: [str(i).lower() for i in x]).to_dict()

    print(f"\n3. Processando as PRs restantes...\n")
    print("=" * 80)
    write_to_log(f"\nRetomando processamento. Pulando {len(processed_prs)} PRs já feitas...\n" + "=" * 80)

    for idx, row in df_pr.iterrows():
        raw_agent = str(row.get("agent", "")).lower()

        mapped_agent = None
        for base_agent in heuristics.keys():
            if base_agent.lower() in raw_agent:
                mapped_agent = base_agent
                break
        if not mapped_agent: continue

        pr_id = str(row.get("id"))

        # PULA PR JÁ FEITA!
        if pr_id in processed_prs:
            continue

        agent = mapped_agent
        pr_number = row.get("number")
        repo_url = row.get("html_url", "")

        try:
            owner, repo = repo_url.replace(f"/pull/{pr_number}", "").rstrip('/').split('/')[-2:]
        except:
            continue

        active_keys = list(heuristics[agent].keys())

        header_msg = f"\n[{agent.upper()}] Analisando PR #{pr_number} (ID BD: {pr_id} | Repo: {owner}/{repo})"
        print(header_msg)
        write_to_log(header_msg)

        pr_author_user = str(row.get("user", "")).lower()
        pr_commits_authors = commits_authors_dict.get(int(pr_id), [])
        pr_commits_committers = commits_committers_dict.get(int(pr_id), [])
        pr_commit_msgs = commits_msgs_dict.get(int(pr_id), [])
        pr_labels = labels_dict.get(int(pr_id), [])

        api_context = fetch_all_pr_context_from_api(owner, repo, pr_number)

        score = 0
        row_result = {"pr_id": pr_id}

        for key in active_keys:
            match = False
            expected_values = heuristics[agent][key]
            console_str = ""
            file_str = ""

            if key == "author_names":
                match = (
                        any(exp in pr_author_user for exp in expected_values) or
                        any(any(exp in a for exp in expected_values) for a in pr_commits_authors) or
                        any(any(exp in c for exp in expected_values) for c in pr_commits_committers) or
                        any(any(exp in a for exp in expected_values) for a in api_context["authors"])
                )
                console_str = f"[BD: User '{pr_author_user}', Authors {truncate_list(pr_commits_authors, 2)}, Committers {truncate_list(pr_commits_committers, 2)}] | [API: {truncate_list(api_context['authors'], 2)}]"
                file_str = f"[BD: User '{pr_author_user}', Authors: {pr_commits_authors}, Committers: {pr_commits_committers}] | [API: {api_context['authors']}]"

            elif key == "author_mails":
                match = (
                        any(any(exp in a for exp in expected_values) for a in pr_commits_authors) or
                        any(any(exp in c for exp in expected_values) for c in pr_commits_committers) or
                        any(any(exp in e for exp in expected_values) for e in api_context["emails"])
                )
                console_str = f"[BD: Authors {truncate_list(pr_commits_authors, 2)}, Committers {truncate_list(pr_commits_committers, 2)}] | [API: {truncate_list(api_context['emails'], 2)}]"
                file_str = f"[BD: Authors: {pr_commits_authors}, Committers: {pr_commits_committers}] | [API: {api_context['emails']}]"

            elif key == "labels":
                match = any(any(exp in lbl for exp in expected_values) for lbl in pr_labels)
                console_str = f"[BD: {truncate_list(pr_labels)}] | [API: N/A]"
                file_str = f"[BD: {pr_labels}] | [API: N/A]"

            elif key == "commit_message_prefix":
                match = (
                        any(any(exp in msg for exp in expected_values) for msg in pr_commit_msgs) or
                        any(any(exp in msg for exp in expected_values) for msg in api_context["commit_msgs"]) or
                        any(exp in api_context["pr_body"] for exp in expected_values)
                )
                console_str = f"[BD: {truncate_list(pr_commit_msgs, 2)}] | [API: {truncate_list(api_context['commit_msgs'], 2)} | Body: '{api_context['pr_body'][:50]}...']"
                file_str = f"[BD: {pr_commit_msgs}] | [API: {api_context['commit_msgs']} | Corpo da PR: {api_context['pr_body']}]"

            elif key == "files":
                match = any(any(exp in f for exp in expected_values) for f in api_context["files"])
                console_str = f"[BD: N/A] | [API: {truncate_list(api_context['files'], 5)}]"
                file_str = f"[BD: N/A] | [API: {api_context['files']}]"

            elif key == "branch_name_prefix":
                match = any(exp.rstrip('/') in api_context["branch"] for exp in expected_values)
                console_str = f"[BD: N/A] | [API: '{api_context['branch']}']"
                file_str = console_str

            row_result[key] = '✓' if match else '✗'
            if match: score += 1

            result_mark = '[SIM] ✓' if match else '[NÃO] ✗'

            print(f" ├─ [{key}]")
            print(f" │   ├─ Buscando por: {expected_values}")
            print(f" │   ├─ Verificado  : {console_str}")
            print(f" │   └─ Resultado   : {result_mark}")

            write_to_log(f" ├─ [{key}]")
            write_to_log(f" │   ├─ Buscando por: {expected_values}")
            write_to_log(f" │   ├─ Verificado  : {file_str}")
            write_to_log(f" │   └─ Resultado   : {result_mark}")

        total_active = len(active_keys)
        porcentagem = (score / total_active) * 100 if total_active > 0 else 0

        row_result["score_fraction"] = f"{score}/{total_active}"
        row_result["agentic_percentage"] = f"{porcentagem:.1f}%"

        excel_data[agent].append(row_result)
        plot_data.append({"Agent": agent, "Agentic Score (%)": porcentagem})

        footer_msg = f" └─ PONTUAÇÃO FINAL DA PR: {score}/{total_active} ({porcentagem:.1f}%)\n" + "-" * 80
        print(footer_msg)
        write_to_log(footer_msg)

        # SALVAMENTO EM TEMPO REAL: Toda PR processada atualiza o Master.
        save_excel_continuously(excel_data)

    print("\n4. Gerando Gráfico Final (Processamento 100% Concluído)...")
    write_to_log("\nAnálise concluída. Gerando BoxPlot final...")

    df_plot = pd.DataFrame(plot_data)
    if not df_plot.empty:
        plt.figure(figsize=(10, 6))
        sns.boxplot(data=df_plot, x="Agent", y="Agentic Score (%)", palette="Set2")
        plt.title("Grau de Agência (Score de Heurísticas) por Agente")
        plt.ylabel("Score (%)")
        plt.ylim(-5, 105)
        plt.grid(axis='y', linestyle='--', alpha=0.7)
        plt.savefig(PLOT_FILE, dpi=300, bbox_inches='tight')
        print(f" -> Gráfico salvo como {PLOT_FILE} com sucesso!")
        write_to_log(f" -> Gráfico salvo como {PLOT_FILE} com sucesso!")


if __name__ == "__main__":
    main()