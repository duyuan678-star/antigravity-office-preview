# Contributing

## Local Development

### Backend (`server/`)
1. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```
2. Run unit/protocol checks against `server/main.py` over stdio.

### Frontend (`ui/`)
Requires Node.js 20+:
```bash
cd ui
npm install
npm run build
```
`vite-plugin-singlefile` compiles `src/` into a single self-contained `ui/dist/index.html` compatible with Antigravity's strict iframe CSP. Please commit the rebuilt `ui/dist/index.html` when updating `ui/src/`.
