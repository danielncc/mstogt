- Microsoft Entra admin center->new register(Personal Microsoft accounts)->**Application (client) ID**
- API permissions → Add a permission → Microsoft Graph → Delegated permission,Tasks.Read 
- Authentication->Allow public client flows

py -3 -m venv .venv

.\.venv\Scripts\Activate.ps1

python -m pip install --upgrade pip

pip install -r requirements.txt

$env:MICROSOFT_CLIENT_ID = "Application (client) ID" 

python .\migrate_ms_todo_to_google_tasks.py --export

- login on microsoft.com/login
- Google Cloud Console-new project(desktop app)->download **credentials.json**
- APIs & Services → Library->Google Tasks API
- **credentials.json** in this directory
- python .\migrate_ms_todo_to_google_tasks.py --import-google
 
# Migração Microsoft To Do → Google Tasks

Esta ferramenta faz uma **cópia** das listas e tarefas da conta pessoal Microsoft para o Google Tasks. Ela não apaga, altera nem conclui tarefas na origem.

## O que é transferido

- Listas do Microsoft To Do, criando uma lista equivalente no Google Tasks.
- Títulos, descrições/notas, tarefas concluídas e datas de vencimento (a data).
- Itens de checklist, convertidos em subtarefas vinculadas à tarefa principal.
- Referências a categorias, importância, estado original, horário de início/vencimento, lembretes, recorrência, data de conclusão, datas de criação/modificação e links relacionados, acrescentadas às notas quando não há campo equivalente no Google Tasks.
- Backup completo da resposta da API do Microsoft Graph em `microsoft_to_do_backup.json`.

## Limitações importantes

A API do Google Tasks só armazena a **data** do vencimento; não armazena o horário. O Google Tasks não tem campos equivalentes para prioridade, início, lembrete ou recorrência pela API. Esses dados são preservados como texto nas notas e no JSON, mas lembretes e repetições não passam a funcionar automaticamente. Anexos são preservados no backup como metadados quando a API os retorna; os arquivos não são copiados para o Google Tasks.

O Google Tasks limita as notas a 8.192 caracteres. Se uma tarefa exceder esse limite, a nota será truncada no destino; o backup JSON permanece integral.

## 1. Registrar um aplicativo Microsoft para leitura

1. Acesse [Microsoft Entra admin center – App registrations](https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade).
2. Crie um registro de aplicativo.
3. Em **Supported account types**, escolha a opção que aceita **Personal Microsoft accounts** (conta pessoal; pode ser “Accounts in any organizational directory and personal Microsoft accounts” ou “Personal Microsoft accounts only”).
4. Em **API permissions → Add a permission → Microsoft Graph → Delegated permissions**, adicione `Tasks.Read`. Em um tenant Azure AD B2C essa permissão não aparece; pule este passo, pois o `Tasks.Read` é solicitado dinamicamente no login.
5. Copie o **Application (client) ID**.
6. Em **Authentication**, habilite **Allow public client flows** (fluxos de cliente público), se essa opção for apresentada.
7. Não crie nem compartilhe um Client Secret. O script usa autenticação de dispositivo e somente a permissão delegada `Tasks.Read`.

## 2. Preparar Google Tasks API

1. Acesse [Google Cloud Console](https://console.cloud.google.com/).
2. Crie ou selecione um projeto.
3. Em **APIs & Services → Library**, habilite **Google Tasks API**.
4. Configure a tela de consentimento OAuth. Se o app estiver em modo de teste, adicione a sua conta Google como usuário de teste. Use o endereço `@gmail.com`; o alias `@googlemail.com` é recusado.
5. Em **APIs & Services → Credentials**, crie um **OAuth client ID** do tipo **Desktop app**.
6. Baixe o JSON e salve-o nesta pasta com o nome `credentials.json`.

O arquivo `credentials.json` é privado: não o envie a ninguém nem o publique. O script cria `google_tasks_token.json` depois do primeiro login; também mantenha esse arquivo privado.

## 3. Instalar e executar no Windows (PowerShell)

Abra o PowerShell nesta pasta e execute (sem o launcher `py`, use `python3 -m venv .venv`):

```powershell
py -3 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
$env:MICROSOFT_CLIENT_ID = "COLE_AQUI_O_APPLICATION_CLIENT_ID"
python .\migrate_ms_todo_to_google_tasks.py --export
```

O login da Microsoft exibirá um código e um endereço. Abra o endereço, entre na sua conta pessoal Microsoft e autorize a leitura. O script salvará `microsoft_to_do_backup.json` localmente.

**Revise o backup antes da importação.** Depois, coloque `credentials.json` nesta pasta e execute:

```powershell
python .\migrate_ms_todo_to_google_tasks.py --import-google
```

O navegador abrirá para você escolher e autorizar a conta Google de destino. Confira que é a conta correta.

Para fazer exportação e importação na mesma execução, depois de configurar as duas autenticações, use `python .\migrate_ms_todo_to_google_tasks.py --all`.

## 4. Retomar ou conferir

- `microsoft_to_do_backup.json`: cópia local dos dados retornados pelo Microsoft Graph.
- `migration_state.json`: IDs das listas/tarefas já criadas no Google Tasks. Ele permite continuar após uma interrupção sem duplicar os itens já registrados.
- `msal_token_cache.json` e `google_tasks_token.json`: tokens locais de autenticação; mantenha-os privados.

Não apague `migration_state.json` antes de concluir a migração. Apagá-lo e executar a importação novamente pode criar duplicatas.

## Segurança

- O escopo Microsoft solicitado é somente `Tasks.Read`.
- O escopo Google solicitado é `https://www.googleapis.com/auth/tasks`.
- A operação no Microsoft To Do é somente leitura.
- Os arquivos de backup, tokens e credenciais ficam no seu computador.
- Depois de conferir tudo no Google Tasks, mantenha uma cópia segura do backup. Não remova as listas originais até validar a migração.


## Error
**AADSTS16000** error happens when you try to open the Microsoft Entra / Azure portal (ADIbizaUX, client ID 74658136-14ec-4630-ad9b-26e160ff0fc6) using a personal Microsoft account (live.com) that does not exist as a user or guest in the Microsoft Services tenant.Follow these steps to resolve it:1.Open an InPrivate or Incognito browser window 
1.Open a new InPrivate (Edge) or Incognito (Chrome) window so cached Microsoft login cookies or active sessions do not force the wrong account.Verification: A clean private browser window opens with no active account avatar in the top corner.
2.Go directly to the Azure or Entra portal.Navigate to [https://portal.azure.com](https://portal.azure.com) or [https://entra.microsoft.com](https://entra.microsoft.com).Verification: The Microsoft sign-in screen loads and asks for an email, phone, or Skype account.
3.Sign in with a work or school account.Enter a work or school account (user@yourdomain.onmicrosoft.com or a custom domain synced to Microsoft Entra ID) that has access to the target directory, rather than a personal @outlook.com / @hotmail.com / live.com address.Verification: You are signed in and land on the Azure or Microsoft Entra dashboard instead of seeing AADSTS16000.4.Switch directories or request guest access if needed.
If you are already signed into a work account in the wrong directory, click your profile icon in the top-right corner, select Switch directory, and choose the right tenant. If you must use an external account, ask that tenant's administrator to invite your account as a Guest user in Microsoft Entra ID first.Verification: The active directory name in the top-right profile menu matches the tenant you need to manage, and portal resources load without AADSTS16000.
