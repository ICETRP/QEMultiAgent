# QE Agent: setting up on an office PC

## Quick start
1. Unzip to a normal folder, e.g. `C:\Users\<you>\QEAgent` (avoid OneDrive-synced folders and very long paths).
2. Double-click **`setup.bat`** (one time, 3–10 minutes). No admin rights needed.
3. Open **`.env`** in Notepad and set:
   - `COPILOT_GITHUB_TOKEN=github_pat_...` (fine-grained token with **Copilot Requests**; see below)
   - `BROWSER_CHANNEL=msedge` if setup said the Chromium download was blocked
4. Double-click **`run.bat`** and open http://localhost:8000.

Or skip installing altogether and use the hosted version: https://qe-agent.onrender.com (user `admin`, password from Render → Environment).

## Requirements
- Windows 10/11, **Python 3.11+** (python.org, Microsoft Store, or your Company Portal). On python.org's installer, tick *Add python.exe to PATH*.
- Internet access to: `pypi.org`, `files.pythonhosted.org`, `github.com`, `api.githubcopilot.com` (Copilot), plus the sites you test.
- A **GitHub Copilot** seat. Fine-grained token: GitHub → Settings → Developer settings → Fine-grained tokens → Account permissions → **Copilot Requests**.
  If your Copilot comes from a company plan and the org blocks personal tokens, ask your GitHub admin, or set another provider in `.env` (e.g. `LLM_PROVIDER=azure` with your company's Azure OpenAI endpoint).

## Proxy
If `setup.bat` fails to download packages, open Command Prompt in the folder and set your company proxy first (ask IT for the address):
```bat
set HTTPS_PROXY=http://proxy.company.com:8080
set HTTP_PROXY=http://proxy.company.com:8080
setup.bat
```
Add the same two lines to `.env` (without `set`) so Copilot and the tests also use the proxy.

## Company SSL inspection ("certificate verify failed")
Recent pip versions trust the Windows certificate store automatically. If an error still mentions certificates, ask IT for the company root certificate (`.pem`) and add to `.env`:
```
SSL_CERT_FILE=C:\path\to\company-root.pem
REQUESTS_CA_BUNDLE=C:\path\to\company-root.pem
NODE_EXTRA_CA_CERTS=C:\path\to\company-root.pem
```

## Browser downloads blocked
Set `BROWSER_CHANNEL=msedge` in `.env`. Test runs and page inspection then use the installed Microsoft Edge; no Chromium download needed.

## Port 8000 already in use
Edit `run.bat` and change `--port 8000` to e.g. `--port 8010`, then open http://localhost:8010.

## Security
- `.env` holds your token: never email it or commit it. The zip you received does not contain one.
- To let colleagues on the office network use your running copy, set `APP_PASSWORD` in `.env` first.
