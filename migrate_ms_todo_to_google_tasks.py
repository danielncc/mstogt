#!/usr/bin/env python3
"""Copia listas e tarefas do Microsoft To Do para Google Tasks.

Fluxo recomendado:
  1) python migrate_ms_todo_to_google_tasks.py --export
  2) revise microsoft_to_do_backup.json
  3) coloque credentials.json (OAuth Desktop do Google) nesta pasta
  4) python migrate_ms_todo_to_google_tasks.py --import-google

A origem nunca é alterada. O arquivo migration_state.json permite retomar
uma importação sem recriar itens já importados por esta ferramenta.
"""

from __future__ import annotations

import argparse
import html
from html.parser import HTMLParser
import json
import os
import random
from pathlib import Path
import sys
import time
from typing import Any
from urllib.parse import quote


BASE_DIR = Path(__file__).resolve().parent
BACKUP_FILE = BASE_DIR / "microsoft_to_do_backup.json"
STATE_FILE = BASE_DIR / "migration_state.json"
MSAL_CACHE_FILE = BASE_DIR / "msal_token_cache.json"
GOOGLE_TOKEN_FILE = BASE_DIR / "google_tasks_token.json"
GOOGLE_CREDENTIALS_FILE = BASE_DIR / "credentials.json"
GRAPH_ROOT = "https://graph.microsoft.com/v1.0"
MICROSOFT_SCOPES = ["Tasks.Read"]
GOOGLE_SCOPES = ["https://www.googleapis.com/auth/tasks"]
GOOGLE_NOTES_LIMIT = 8192


class PlainTextHTMLParser(HTMLParser):
    """Converte o corpo HTML das tarefas em texto legível."""

    BLOCK_TAGS = {"p", "div", "br", "li", "tr", "h1", "h2", "h3", "h4"}

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.parts: list[str] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag.lower() in self.BLOCK_TAGS:
            self.parts.append("\n")

    def handle_endtag(self, tag: str) -> None:
        if tag.lower() in self.BLOCK_TAGS:
            self.parts.append("\n")

    def handle_data(self, data: str) -> None:
        self.parts.append(data)


def html_to_text(value: str) -> str:
    parser = PlainTextHTMLParser()
    parser.feed(value)
    text = "".join(parser.parts)
    lines = [" ".join(line.split()) for line in text.splitlines()]
    return "\n".join(line for line in lines if line).strip() or html.unescape(value)


def save_json_atomic(path: Path, data: Any) -> None:
    temporary = path.with_suffix(path.suffix + ".tmp")
    temporary.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    temporary.replace(path)


def load_json(path: Path, default: Any) -> Any:
    if not path.exists():
        return default
    return json.loads(path.read_text(encoding="utf-8"))


def get_microsoft_token() -> str:
    try:
        import msal
    except ImportError as exc:
        raise RuntimeError("Dependência ausente. Execute: pip install -r requirements.txt") from exc
    client_id = os.environ.get("MICROSOFT_CLIENT_ID", "").strip()
    if not client_id:
        client_id = input("Client ID do aplicativo Microsoft (Entra ID): ").strip()
    if not client_id:
        raise RuntimeError("O Client ID da Microsoft é obrigatório.")

    cache = msal.SerializableTokenCache()
    if MSAL_CACHE_FILE.exists():
        cache.deserialize(MSAL_CACHE_FILE.read_text(encoding="utf-8"))

    app = msal.PublicClientApplication(
        client_id=client_id,
        authority="https://login.microsoftonline.com/consumers",
        token_cache=cache,
    )
    accounts = app.get_accounts()
    result = app.acquire_token_silent(MICROSOFT_SCOPES, account=accounts[0]) if accounts else None

    if not result:
        flow = app.initiate_device_flow(scopes=MICROSOFT_SCOPES)
        if not flow or "user_code" not in flow:
            raise RuntimeError(f"Não foi possível iniciar o login Microsoft: {flow}")
        print("\nEntre na sua conta Microsoft pessoal para autorizar a leitura do To Do:")
        print(flow["message"])
        result = app.acquire_token_by_device_flow(flow)

    if "access_token" not in result:
        raise RuntimeError(
            "Falha na autenticação Microsoft: "
            + result.get("error_description", result.get("error", "erro desconhecido"))
        )
    if cache.has_state_changed:
        MSAL_CACHE_FILE.write_text(cache.serialize(), encoding="utf-8")
    return result["access_token"]


def graph_get(url: str, token: str) -> dict[str, Any]:
    try:
        import requests
    except ImportError as exc:
        raise RuntimeError("Dependência ausente. Execute: pip install -r requirements.txt") from exc
    headers = {"Authorization": f"Bearer {token}", "Accept": "application/json"}
    for attempt in range(7):
        response = requests.get(url, headers=headers, timeout=60)
        if response.status_code == 429 or 500 <= response.status_code < 600:
            delay = int(response.headers.get("Retry-After", min(2 ** attempt, 60)))
            print(f"Microsoft Graph respondeu {response.status_code}; nova tentativa em {delay}s.")
            time.sleep(delay)
            continue
        if not response.ok:
            raise RuntimeError(f"Erro Microsoft Graph {response.status_code}: {response.text[:1200]}")
        return response.json()
    raise RuntimeError(f"Microsoft Graph não respondeu após várias tentativas: {url}")


def graph_collection(url: str, token: str) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    next_url: str | None = url
    while next_url:
        page = graph_get(next_url, token)
        items.extend(page.get("value", []))
        next_url = page.get("@odata.nextLink")
    return items


def graph_optional_collection(url: str, token: str, relation_name: str) -> list[dict[str, Any]]:
    try:
        return graph_collection(url, token)
    except RuntimeError as exc:
        # A relação pode não existir em determinada tarefa. Identificamos o
        # endpoint para diferenciar checklist, links e anexos no diagnóstico.
        print(f"Aviso: não foi possível ler a relação opcional '{relation_name}'.")
        print(f"  Endpoint: {url}")
        print(f"  Detalhe: {exc}")
        if "Microsoft Graph 401" in str(exc) or "Microsoft Graph 403" in str(exc):
            print(
                "  Diagnóstico: a Microsoft recusou a leitura desta relação. "
                "Tasks.Read é a permissão delegada documentada para este endpoint. "
                "Confirme que o token foi emitido após consentir Tasks.Read; "
                "não adicione Tasks.ReadWrite para esta migração."
            )
        return []


def export_microsoft_to_do() -> dict[str, Any]:
    token = get_microsoft_token()
    lists = graph_collection(f"{GRAPH_ROOT}/me/todo/lists?$top=100", token)
    exported_lists: list[dict[str, Any]] = []

    print(f"Foram encontradas {len(lists)} listas no Microsoft To Do.")
    for index, task_list in enumerate(lists, start=1):
        list_id = task_list["id"]
        safe_id = quote(list_id, safe="")
        print(f"[{index}/{len(lists)}] Lendo lista: {task_list.get('displayName', 'Sem nome')}")
        tasks = graph_collection(
            f"{GRAPH_ROOT}/me/todo/lists/{safe_id}/tasks?$top=100", token
        )
        enriched_tasks: list[dict[str, Any]] = []
        for task in tasks:
            task_id = task["id"]
            safe_task_id = quote(task_id, safe="")
            base = f"{GRAPH_ROOT}/me/todo/lists/{safe_id}/tasks/{safe_task_id}"
            checklist = graph_optional_collection(
                f"{base}/checklistItems", token, "itens de checklist"
            )
            linked_resources = graph_optional_collection(
                f"{base}/linkedResources", token, "recursos/links vinculados"
            )
            attachments: list[dict[str, Any]] = []
            if task.get("hasAttachments"):
                attachments = graph_optional_collection(
                    f"{base}/attachments", token, "metadados de anexos"
                )
            enriched = dict(task)
            enriched["_migration_checklistItems"] = checklist
            enriched["_migration_linkedResources"] = linked_resources
            enriched["_migration_attachments_metadata"] = attachments
            enriched_tasks.append(enriched)

        exported_lists.append({"list": task_list, "tasks": enriched_tasks})

    backup = {
        "format": "microsoft-to-do-export-v1",
        "exportedAtUtc": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
        "source": "Microsoft To Do via Microsoft Graph v1.0",
        "accountType": "personal",
        "lists": exported_lists,
    }
    save_json_atomic(BACKUP_FILE, backup)
    total_tasks = sum(len(item["tasks"]) for item in exported_lists)
    total_checklist = sum(
        len(task.get("_migration_checklistItems", []))
        for item in exported_lists for task in item["tasks"]
    )
    print("\nExportação concluída.")
    print(f"Listas: {len(exported_lists)} | Tarefas: {total_tasks} | Itens de checklist: {total_checklist}")
    print(f"Backup salvo em: {BACKUP_FILE}")
    return backup


def get_google_service():
    if not GOOGLE_CREDENTIALS_FILE.exists():
        raise FileNotFoundError(
            f"Não encontrei {GOOGLE_CREDENTIALS_FILE.name}. Baixe as credenciais OAuth "
            "do tipo Aplicativo para computador no Google Cloud e salve com esse nome "
            "nesta pasta. Consulte o README.md."
        )
    from google.auth.transport.requests import Request
    from google.oauth2.credentials import Credentials
    from google_auth_oauthlib.flow import InstalledAppFlow
    from googleapiclient.discovery import build

    creds = None
    if GOOGLE_TOKEN_FILE.exists():
        creds = Credentials.from_authorized_user_file(str(GOOGLE_TOKEN_FILE), GOOGLE_SCOPES)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            flow = InstalledAppFlow.from_client_secrets_file(
                str(GOOGLE_CREDENTIALS_FILE), GOOGLE_SCOPES
            )
            creds = flow.run_local_server(port=0, prompt="consent", access_type="offline")
        GOOGLE_TOKEN_FILE.write_text(creds.to_json(), encoding="utf-8")
    return build("tasks", "v1", credentials=creds, cache_discovery=False)


# Intervalo mínimo entre chamadas de escrita ao Google Tasks. Pode ser
# ajustado no PowerShell com GOOGLE_TASKS_WRITE_INTERVAL_SECONDS (segundos).
# 1.2 s equivale a, no máximo, aproximadamente 50 operações por minuto.
GOOGLE_WRITE_INTERVAL_SECONDS = max(
    0.5, float(os.environ.get("GOOGLE_TASKS_WRITE_INTERVAL_SECONDS", "1.2"))
)
_LAST_GOOGLE_WRITE_AT = 0.0


def _google_error_reason(exc: Exception) -> str | None:
    """Extrai o motivo estruturado retornado pela Google API, quando disponível."""
    content = getattr(exc, "content", None)
    if not content:
        return None
    try:
        payload = json.loads(content.decode("utf-8") if isinstance(content, bytes) else content)
        errors = payload.get("error", {}).get("errors", [])
        if errors:
            return errors[0].get("reason")
        details = payload.get("error", {}).get("details", [])
        for detail in details:
            if detail.get("reason"):
                return detail["reason"]
    except (ValueError, TypeError, AttributeError):
        pass
    return None


def _wait_before_google_write() -> None:
    """Espaça globalmente todas as operações de criação, inclusive listas e subtarefas."""
    global _LAST_GOOGLE_WRITE_AT
    now = time.monotonic()
    remaining = GOOGLE_WRITE_INTERVAL_SECONDS - (now - _LAST_GOOGLE_WRITE_AT)
    if _LAST_GOOGLE_WRITE_AT and remaining > 0:
        time.sleep(remaining)
    _LAST_GOOGLE_WRITE_AT = time.monotonic()


def execute_with_retry(request_obj):
    from googleapiclient.errors import HttpError

    # A espera é aplicada a cada tentativa, não apenas à primeira chamada.
    # quotaExceeded pode vir como 403 (além do 429 mais comum para rate limit).
    for attempt in range(8):
        _wait_before_google_write()
        try:
            return request_obj.execute(num_retries=0)
        except HttpError as exc:
            status = getattr(getattr(exc, "resp", None), "status", None)
            reason = _google_error_reason(exc)
            retryable = status in (429, 500, 502, 503, 504) or (
                status == 403 and reason in {"quotaExceeded", "rateLimitExceeded", "userRateLimitExceeded"}
            )
            if not retryable:
                raise

            headers = getattr(getattr(exc, "resp", None), "headers", {}) or {}
            retry_after = headers.get("retry-after") or headers.get("Retry-After")
            try:
                server_delay = float(retry_after) if retry_after else 0.0
            except (TypeError, ValueError):
                server_delay = 0.0
            exponential = min(2 ** attempt, 120)
            delay = max(server_delay, exponential) + random.uniform(0.2, 1.0)
            print(
                f"Google Tasks respondeu HTTP {status} ({reason or 'sem motivo detalhado'}); "
                f"aguardando {delay:.1f}s antes de tentar novamente "
                f"({attempt + 1}/8)."
            )
            time.sleep(delay)
    raise RuntimeError(
        "Google Tasks continuou recusando a operação por limite de uso após 8 tentativas. "
        "O estado migration_state.json foi preservado; aguarde e execute --import-google novamente."
    )


def date_part(value: Any) -> str | None:
    if not isinstance(value, dict):
        return None
    raw = value.get("dateTime")
    if not raw or len(raw) < 10:
        return None
    return raw[:10]


def original_datetime(value: Any) -> str | None:
    if not isinstance(value, dict):
        return None
    date_time = value.get("dateTime")
    timezone = value.get("timeZone")
    if not date_time:
        return None
    return f"{date_time} ({timezone})" if timezone else str(date_time)


def append_note_metadata(task: dict[str, Any], checklist: list[dict[str, Any]],
                         linked: list[dict[str, Any]], attachments: list[dict[str, Any]]) -> str:
    body = task.get("body") or {}
    content = body.get("content") or ""
    if (body.get("contentType") or "text").lower() == "html":
        content = html_to_text(content)
    content = str(content).strip()
    metadata: list[str] = []

    # Estes campos não têm equivalente funcional no recurso Google Tasks.
    fields = [
        ("Estado original Microsoft", task.get("status")),
        ("Importância original", task.get("importance")),
        ("Início original", original_datetime(task.get("startDateTime"))),
        ("Prazo original (data/hora)", original_datetime(task.get("dueDateTime"))),
        ("Lembrete original", original_datetime(task.get("reminderDateTime")) if task.get("isReminderOn") else None),
        ("Lembrete ativado", "Sim" if task.get("isReminderOn") else ("Não" if "isReminderOn" in task else None)),
        ("Concluída em (Microsoft)", original_datetime(task.get("completedDateTime"))),
        ("Criada em (Microsoft)", task.get("createdDateTime")),
        ("Modificada em (Microsoft)", task.get("lastModifiedDateTime")),
    ]
    for label, value in fields:
        if value not in (None, ""):
            metadata.append(f"{label}: {value}")

    categories = task.get("categories") or []
    if categories:
        metadata.append("Categorias: " + ", ".join(str(x) for x in categories))
    recurrence = task.get("recurrence")
    if recurrence:
        metadata.append("Recorrência original (não ativa no Google Tasks): " +
                        json.dumps(recurrence, ensure_ascii=False, separators=(",", ":")))

    if linked:
        metadata.append("Recursos/links vinculados na Microsoft:")
        for item in linked:
            label = item.get("displayName") or item.get("applicationName") or "Recurso vinculado"
            uri = item.get("webUrl") or item.get("externalUrl") or item.get("url")
            metadata.append(f"- {label}" + (f": {uri}" if uri else ""))

    if attachments:
        metadata.append("Anexos de origem (metadados; arquivos não são copiados para o Google Tasks):")
        for item in attachments:
            metadata.append(
                f"- {item.get('name', 'Anexo')} | {item.get('contentType', 'tipo desconhecido')} "
                f"| {item.get('size', 'tamanho desconhecido')} bytes"
            )
    elif task.get("hasAttachments"):
        metadata.append("A tarefa tinha anexos na Microsoft; consulte o backup JSON para os dados retornados pela API.")

    if checklist:
        metadata.append("Checklist original também foi importado como subtarefas abaixo desta tarefa.")

    if metadata:
        content = (content + "\n\n" if content else "") + "--- Dados preservados da Microsoft To Do ---\n" + "\n".join(metadata)
    return content


def truncate_notes(notes: str, title: str) -> str:
    # HINT: Google Tasks limita notes a 8192 caracteres.
    if len(notes) > GOOGLE_NOTES_LIMIT:
        print(f"AVISO: nota truncada de {len(notes)} para {GOOGLE_NOTES_LIMIT} caracteres: {title}")
    return notes[:GOOGLE_NOTES_LIMIT]


def google_task_body(source: dict[str, Any], notes: str, *, is_checklist: bool = False) -> dict[str, Any]:
    title = source.get("displayName") if is_checklist else source.get("title")
    title = (title or "(Sem título)").strip()
    body: dict[str, Any] = {
        "title": title[:1024],
        "notes": truncate_notes(notes, title),
        "status": "completed" if (
            source.get("isChecked") if is_checklist else source.get("status") == "completed"
        ) else "needsAction",
    }
    due = None if is_checklist else date_part(source.get("dueDateTime"))
    if due:
        body["due"] = f"{due}T00:00:00.000Z"
    return body


def load_migration_state() -> dict[str, Any]:
    return load_json(STATE_FILE, {"googleLists": {}, "googleTasks": {}, "completed": False})


def import_to_google(backup: dict[str, Any]) -> None:
    service = get_google_service()
    state = load_migration_state()
    list_map: dict[str, str] = state.setdefault("googleLists", {})
    task_map: dict[str, str] = state.setdefault("googleTasks", {})

    totals = {"lists": 0, "tasks": 0, "checklist": 0, "errors": 0}
    for list_record in backup.get("lists", []):
        source_list = list_record.get("list", {})
        source_list_id = source_list.get("id")
        if not source_list_id:
            print("Aviso: lista sem ID ignorada.")
            continue

        if source_list_id not in list_map:
            title = (source_list.get("displayName") or "Lista sem nome").strip()[:1024]
            created_list = execute_with_retry(
                service.tasklists().insert(body={"title": title})
            )
            list_map[source_list_id] = created_list["id"]
            save_json_atomic(STATE_FILE, state)
            totals["lists"] += 1
            print(f"Lista criada no Google Tasks: {title}")

        google_list_id = list_map[source_list_id]
        for source_task in list_record.get("tasks", []):
            source_task_id = source_task.get("id")
            if not source_task_id:
                continue
            map_key = f"{source_list_id}:{source_task_id}"

            if map_key not in task_map:
                checklist = source_task.get("_migration_checklistItems", [])
                linked = source_task.get("_migration_linkedResources", [])
                attachments = source_task.get("_migration_attachments_metadata", [])
                notes = append_note_metadata(source_task, checklist, linked, attachments)
                task_body = google_task_body(source_task, notes)
                created_task = execute_with_retry(
                    service.tasks().insert(tasklist=google_list_id, body=task_body)
                )
                task_map[map_key] = created_task["id"]
                save_json_atomic(STATE_FILE, state)
                totals["tasks"] += 1
            else:
                created_task_id = task_map[map_key]

            created_task_id = task_map[map_key]
            checklist = source_task.get("_migration_checklistItems", [])
            for item_index, source_item in enumerate(checklist):
                source_item_id = source_item.get("id") or f"index-{item_index}"
                item_key = f"{map_key}:checklist:{source_item_id}"
                if item_key in task_map:
                    continue
                checked_note = ""
                if source_item.get("checkedDateTime"):
                    checked_note = f"Concluída em (Microsoft): {source_item['checkedDateTime']}"
                child_body = google_task_body(source_item, checked_note, is_checklist=True)
                try:
                    child = execute_with_retry(
                        service.tasks().insert(
                            tasklist=google_list_id,
                            parent=created_task_id,
                            body=child_body,
                        )
                    )
                    task_map[item_key] = child["id"]
                    save_json_atomic(STATE_FILE, state)
                    totals["checklist"] += 1
                except Exception as exc:
                    totals["errors"] += 1
                    print(f"Erro ao importar checklist '{source_item.get('displayName', '')}': {exc}")

    state["completed"] = totals["errors"] == 0
    state["lastImportAtUtc"] = time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime())
    save_json_atomic(STATE_FILE, state)
    print("\nResumo da importação:")
    print(f"Novas listas criadas: {totals['lists']}")
    print(f"Novas tarefas criadas: {totals['tasks']}")
    print(f"Subtarefas criadas: {totals['checklist']}")
    print(f"Falhas em subtarefas: {totals['errors']}")
    print(f"Estado da migração: {STATE_FILE}")
    if totals["errors"]:
        print("Execute novamente --import-google para retomar itens que falharam; os itens já registrados serão ignorados.")


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Copia Microsoft To Do (conta pessoal) para Google Tasks, mantendo backup local."
    )
    modes = parser.add_mutually_exclusive_group(required=True)
    modes.add_argument("--export", action="store_true", help="exporta Microsoft To Do para JSON local")
    modes.add_argument("--import-google", action="store_true", help="importa o backup JSON para Google Tasks")
    modes.add_argument("--all", action="store_true", help="exporta e, em seguida, importa para Google Tasks")
    args = parser.parse_args()

    try:
        if args.export or args.all:
            backup = export_microsoft_to_do()
        else:
            if not BACKUP_FILE.exists():
                raise FileNotFoundError("Backup não encontrado. Execute primeiro com --export.")
            backup = load_json(BACKUP_FILE, {})
            if backup.get("format") != "microsoft-to-do-export-v1":
                raise RuntimeError("O arquivo de backup não tem o formato esperado.")
        if args.import_google or args.all:
            print("\nA importação cria cópias no Google Tasks; nada será apagado no Microsoft To Do.")
            import_to_google(backup)
        return 0
    except KeyboardInterrupt:
        print("\nOperação interrompida. O backup e o estado já gravados foram mantidos.")
        return 130
    except Exception as exc:
        print(f"\nERRO: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
