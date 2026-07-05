# xlsx-guardrail

Catches silent corruption Excel/openpyxl/pandas introduce in long digit
identifier columns (ICCID, IMSI, MSISDN, etc) — the kind of bug where a
20-digit ICCID quietly loses its trailing digits because Excel stored it
as a floating-point number instead of text. Run it localy with docker compose up -- build
and using username: admin password: pass for basic auth.

## How it works

Every cell is read three ways:

1. **Raw XML** — the exact string sitting in the sheet's `<v>` tag,
   straight out of the `.xlsx` zip, with no numeric interpretation.
2. **openpyxl** — what `openpyxl.load_workbook(..., data_only=True)` parses it as.
3. **pandas** — what `pd.read_excel()` parses it as.

Any mismatch between these is flagged. On top of that, columns matching
known identifier patterns (ICCID, IMSI, MSISDN — matched by header name)
get validated against format rules (length, prefix, digit-only), and any
such column whose cells are stored as Excel's numeric type gets flagged
as a root-cause risk, since that's where precision loss actually happens
— inside Excel, before any Python library ever touches the file.

## Setup

```bash
pip install -r requirements.txt
```

## Run

```bash
python app.py
```

Then open **http://127.0.0.1:5000** in your browser, drop in an `.xlsx`
file, and get an inspection report back.

## Extending the rules

Built-in rules live in `guardrail.py` in `BUILTIN_RULES` /
`AUTO_DETECT_HINTS`. To add a new identifier type, add a `ColumnRule`
and a header-name hint list, e.g.:

```python
BUILTIN_RULES["account_number"] = ColumnRule(
    name="Account Number", exact_length=10,
    description="Internal billing account number",
)
AUTO_DETECT_HINTS["account_number"] = ["account_no", "acct_number"]
```

## Deployment

### Local vs. production, at a glance

|                                     | Local (`docker-compose.yml`)                                                | Prod (`docker-compose.prod.yml`)                                                                                         |
| ----------------------------------- | --------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------ |
| Containers                          | 1 (just the app)                                                            | 3 (app + nginx + certbot)                                                                                                |
| What's exposed to the network       | App itself, port `5000` published directly                                  | Only nginx, ports `80`/`443` — the app has no published port at all                                                      |
| TLS/HTTPS                           | None — plain HTTP                                                           | Required — nginx terminates TLS using a real Let's Encrypt certificate                                                   |
| Domain name                         | Not needed, just `localhost`                                                | Required — DNS has to point a real domain at the server before anything works                                            |
| Auth                                | Optional — works with or without `GUARDRAIL_USER`/`PASS` set                | Mandatory — the compose file refuses to start without `GUARDRAIL_USER`, `GUARDRAIL_PASS`, and `GUARDRAIL_SECRET_KEY` set |
| Where the image comes from          | Always builds fresh from your local `Dockerfile`                            | Can either build locally or pull a prebuilt image from `ghcr.io` (via `GUARDRAIL_IMAGE` in `.env`)                       |
| Rate limiting                       | None                                                                        | nginx limits the upload endpoint to 10 requests/minute/IP                                                                |
| Security headers                    | None                                                                        | nginx adds `X-Frame-Options`, `X-Content-Type-Options`, etc.                                                             |
| Startup                             | One command: `docker compose up --build`                                    | One-time cert bootstrap (`init-letsencrypt.sh`) first, then `docker compose -f docker-compose.prod.yml up -d --build`    |
| Cert renewal                        | N/A                                                                         | Automatic — the `certbot` container checks every 12 hours                                                                |
| File cleanup (`GUARDRAIL_FILE_TTL`) | Same in both — uploaded/corrected files auto-delete after 1 hour by default | Same                                                                                                                     |
| Who can reach it                    | Just you (or your LAN, if you set `HOST=0.0.0.0`)                           | Anyone on the internet with the URL                                                                                      |

This handles ICCID/IMSI data, so treat it like anything else that touches
subscriber identifiers — don't expose it wide open without a reason to.

### Just for you, on your own machine

```bash
python app.py
```

Runs on `waitress` (falls back to Flask's dev server if waitress isn't
installed), bound to `127.0.0.1` by default — not reachable from anywhere
else on the network. Uploaded/corrected files are auto-deleted after 1
hour (`GUARDRAIL_FILE_TTL`, in seconds).

### Sharing with a few teammates on the same network

```bash
HOST=0.0.0.0 GUARDRAIL_USER=admin GUARDRAIL_PASS=pass python app.py
```

`HOST=0.0.0.0` makes it reachable from other machines on the LAN.
Setting `GUARDRAIL_USER` / `GUARDRAIL_PASS` turns on HTTP Basic Auth —
skip both env vars and it stays open, which is fine for localhost-only
use but not once other people can reach it. Also set
`GUARDRAIL_SECRET_KEY` to something random in this mode (used for flash
message cookies).

### Container / server deployment

```bash
docker compose up --build
```

Builds the image, runs it on port 5000, and persists the `uploads/`
folder as a volume. Uncomment the auth/secret-key lines in
`docker-compose.yml` before pointing this at anything beyond your own
machine. To run behind a reverse proxy (nginx, Caddy, an internal load
balancer), just proxy to `http://<container-host>:5000` — the app
speaks plain HTTP, TLS termination happens at the proxy.

docker compose up --build

Open http://localhost:5000 — log in with:

- Username: admin
- Password: pass

### Shipping it on the open internet (nginx + TLS)

This is the setup for a real domain reachable from anywhere. The app
container is **not** published to the host directly — nginx is the only
thing listening on 80/443, and it proxies internally to the app over a
private docker network. Auth is **required**, not optional, in this
config (`docker-compose.prod.yml` refuses to start without
`GUARDRAIL_USER`/`GUARDRAIL_PASS`/`GUARDRAIL_SECRET_KEY` set).

1. Point your domain's DNS A record at the server's IP first — Let's
   Encrypt needs to reach it to verify ownership.

2. Copy the env template and fill in real values:

   ```bash
   cp .env.example .env
   # edit .env: set GUARDRAIL_USER, GUARDRAIL_PASS, GUARDRAIL_SECRET_KEY
   ```

3. Replace `YOUR_DOMAIN_HERE` in `nginx/conf.d/guardrail.conf` with your
   actual domain (two occurrences).

4. Get the first certificate (nginx can't start without it existing yet):

   ```bash
   ./scripts/init-letsencrypt.sh yourdomain.com you@example.com
   ```

5. Bring up the full stack:
   ```bash
   docker compose -f docker-compose.prod.yml up -d --build
   ```

Certificates auto-renew via the `certbot` service every 12 hours (a
no-op unless within 30 days of expiry). The nginx config also rate-limits
the upload endpoint (10 requests/minute/IP) and matches the app's own
25 MB upload cap.

### What NOT to do

Don't run this with Flask's built-in dev server (`app.run(debug=True)`)
anywhere reachable beyond localhost — it's single-threaded, has no
production hardening, and debug mode can leak stack traces. `waitress`
or the Docker setup above are the floor for anything multi-user.

## CI/CD

Two workflows live in `.github/workflows/`:

- **`ci.yml`** — runs on every push (except `main`) and every pull request:
  installs dependencies, lints with `flake8`, runs the `pytest` suite
  (`tests/`). Nothing merges or deploys without this passing.
- **`deploy.yml`** — runs on every push to `main` (or manually via the
  Actions tab): re-runs the CI suite as a gate, builds the Docker image,
  pushes it to GitHub Container Registry (`ghcr.io`), then SSHes into
  your server and does `docker compose pull && up -d`.

### One-time setup before this works

1. **Push this repo to GitHub** (see below).

2. **Make the package pullable from your server.** After the first
   successful `deploy.yml` run, go to your GitHub profile → Packages →
   `xlsx-guardrail` → Package settings, and either make it public, or
   generate a PAT with `read:packages` and run
   `docker login ghcr.io -u <you> -p <pat>` once on the server.

3. **Add these repository secrets** (Settings → Secrets and variables →
   Actions → New repository secret):

   | Secret           | Value                                                                                                       |
   | ---------------- | ----------------------------------------------------------------------------------------------------------- |
   | `DEPLOY_HOST`    | your server's IP or hostname                                                                                |
   | `DEPLOY_USER`    | the SSH user (e.g. `deploy`)                                                                                |
   | `DEPLOY_SSH_KEY` | the **private** key that matches a public key already in that user's `~/.ssh/authorized_keys` on the server |

4. **On the server itself**, `xlsx-guardrail/` must already exist with
   `.env` filled in (including `GUARDRAIL_IMAGE=ghcr.io/<owner>/<repo>:latest`,
   matching your actual GitHub repo) and the nginx/certbot setup already
   done per the section above — `deploy.yml` only pulls and restarts the
   app container, it doesn't run the one-time TLS bootstrap.

After that, every push to `main` automatically tests, builds, and
redeploys. No SSH-ing in by hand for routine updates.

## Uploading this to GitHub

```bash
cd xlsx-guardrail
git init
git add .
git commit -m "Initial commit"
git branch -M main
git remote add origin https://github.com/<your-username>/xlsx-guardrail.git
git push -u origin main
```

`.gitignore` already excludes `.env`, TLS certs, and anything in
`uploads/` — double check `git status` before your first commit that
none of those show up as staged, especially if you'd already created a
`.env` locally while testing.

## Files

- `app.py` — Flask routes (upload page, analyze/report page)
- `guardrail.py` — the actual detection engine, usable standalone:
  ```python
  from guardrail import run_guardrail
  report = run_guardrail("mydata.xlsx")
  print(report.total_issues, report.affected_columns)
  ```
- `templates/`, `static/` — the web UI
