#!/usr/bin/env bash
#
# SlideKit — one-command start.
#
# Does everything needed to go from a fresh checkout to a working add-in:
#   1. verifies Node and the project files
#   2. installs dependencies if missing
#   3. builds icon assets and the manifest icons if missing
#   4. sideloads the add-in manifest into PowerPoint (idempotent)
#   5. reports the export engine and warns about optional pieces (AI key)
#   6. starts the local HTTPS server in the foreground, where the logs stream
#
# Usage:
#   ./start.sh              start everything
#   ./start.sh --skip-install   don't run npm install even if node_modules is absent
#   ./start.sh --no-sideload    start the server without touching PowerPoint
#
set -euo pipefail

# Resolve the script's own directory so the script works from anywhere.
ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$ROOT"

BOLD=$'\033[1m'; DIM=$'\033[2m'; RED=$'\033[31m'; GREEN=$'\033[32m'
YELLOW=$'\033[33m'; BLUE=$'\033[34m'; RESET=$'\033[0m'

step()  { printf '%s▸%s %s\n' "$BLUE" "$RESET" "$1"; }
ok()    { printf '  %s✓%s %s\n' "$GREEN" "$RESET" "$1"; }
warn()  { printf '  %s!%s %s\n' "$YELLOW" "$RESET" "$1"; }
fail()  { printf '  %s✗%s %s\n' "$RED" "$RESET" "$1"; }
dim()   { printf '  %s%s%s\n' "$DIM" "$1" "$RESET"; }

SKIP_INSTALL=false
DO_SIDELOAD=true
for arg in "$@"; do
  case "$arg" in
    --skip-install) SKIP_INSTALL=true ;;
    --no-sideload)  DO_SIDELOAD=false ;;
    -h|--help)
      sed -n '3,17p' "$0" | sed 's/^# \{0,1\}//'
      exit 0
      ;;
    *)
      fail "Unknown option: $arg (try --help)"
      exit 1
      ;;
  esac
done

printf '\n%sSlideKit%s — starting up\n\n' "$BOLD" "$RESET"

# ---------------------------------------------------------------- 1. node ----
step "Checking Node.js"
if ! command -v node >/dev/null 2>&1; then
  fail "Node.js is not installed. Install Node 18+ from https://nodejs.org"
  exit 1
fi
NODE_MAJOR="$(node -p 'process.versions.node.split(".")[0]')"
if [ "$NODE_MAJOR" -lt 18 ]; then
  fail "Node $(node -v) is too old; 18 or newer is required."
  exit 1
fi
ok "node $(node -v)"

# ------------------------------------------------------------ 2. install ----
step "Installing dependencies"
if [ -d node_modules ] && [ -f node_modules/office-addin-dev-certs/package.json ]; then
  ok "already installed"
elif [ "$SKIP_INSTALL" = true ]; then
  warn "node_modules is missing but --skip-install was given"
else
  dim "npm install (first run only, may take a minute)"
  npm install --no-audit --no-fund
  ok "dependencies installed"
fi

# -------------------------------------------------------- 3. built assets ----
step "Preparing assets"
if [ -f assets/manifest/icon-80.png ]; then
  ok "manifest icons present"
else
  node scripts/make-icons.mjs >/dev/null
  ok "manifest icons generated"
fi

if [ -f src/icons.json ]; then
  ICON_COUNT="$(node -p 'require("./src/icons.json").icons.length' 2>/dev/null || echo '?')"
  ok "icon library present ($ICON_COUNT icons)"
else
  if [ -d node_modules/lucide-static ]; then
    node scripts/build-icons.mjs >/dev/null
    ok "icon library built"
  else
    warn "src/icons.json missing and lucide-static not installed; run: npm run icons"
  fi
fi

# ------------------------------------------------------------ 4. sideload ----
step "Installing the add-in into PowerPoint"
if [ "$DO_SIDELOAD" = true ]; then
  if node scripts/sideload.mjs >/dev/null 2>&1; then
    ok "manifest sideloaded"
    dim "restart PowerPoint (Cmd+Q) if you have not since the last install"
  else
    warn "sideload failed; run: npm run sideload"
  fi
else
  warn "skipped (--no-sideload)"
fi

# ------------------------------------------------------- 5. optional bits ----
step "Checking optional capabilities"

# .env present?
if [ -f server/.env ]; then
  IF_KEY="$(grep -E '^AI_API_KEY=.+' server/.env 2>/dev/null | sed 's/^AI_API_KEY=//' || true)"
  if [ -n "${IF_KEY:-}" ]; then
    ok "AI chat configured"
  else
    warn "server/.env exists but AI_API_KEY is empty — AI chat will be disabled"
    dim "add a key from your provider, then restart"
  fi
else
  warn "no server/.env — AI chat will be disabled"
  dim "cp server/.env.example server/.env   then set AI_API_KEY"
fi

# Export works in-process by default; ppt-master is only needed for ENGINE=pptmaster.
# sed, not grep: under `set -euo pipefail` a grep with no match makes the whole
# command substitution fail and kills the script before the server ever starts.
ENGINE="$(sed -n 's/^ENGINE=//p' "$ROOT/server/.env" 2>/dev/null | tail -1 | tr -d '[:space:]')"
ENGINE="${ENGINE:-pptxgenjs}"
if node -e "require.resolve('pptxgenjs')" >/dev/null 2>&1; then
  ok "export engine ready (${ENGINE})"
else
  fail "pptxgenjs is missing — run npm install"
fi

if [ "$ENGINE" = "pptmaster" ]; then
  PM_DIR="$ROOT/ppt-master"
  if [ -f "$PM_DIR/skills/ppt-master/scripts/svg_to_pptx.py" ] && [ -x "$PM_DIR/.venv/bin/python" ]; then
    ok "ppt-master found with a usable virtualenv"
  else
    fail "ENGINE=pptmaster needs ppt-master and its .venv"
    dim "git clone https://github.com/hugohe3/ppt-master.git ppt-master"
    dim "cd ppt-master && python3 -m venv .venv && .venv/bin/pip install -r requirements.txt"
  fi
else
  dim "ppt-master not needed at ENGINE=pptxgenjs (SVG engine is opt-in)"
fi

# Port already in use? Offer a clear message rather than a stack trace.
PORT="$(node -p 'process.env.PORT || (require("fs").existsSync("server/.env") ? ((require("fs").readFileSync("server/.env","utf8").match(/^PORT=(\d+)/m)||[])[1] || 3000) : 3000)')"
if lsof -nP -iTCP:"$PORT" -sTCP:LISTEN >/dev/null 2>&1; then
  fail "port $PORT is already in use — another instance is probably running"
  dim "stop it first, or change PORT in server/.env"
  exit 1
fi

# --------------------------------------------------------------- 6. start ----
printf '\n%s▸%s Starting the server\n' "$BLUE" "$RESET"
dim "logs stream below; Ctrl+C to stop"
printf '\n'

exec node scripts/serve.mjs
