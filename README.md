# OpenDocGen

OpenDocGen transpiles Conga Composer Word templates into editable HTML and PDFs. It includes a React frontend and a FastAPI backend.

## Run locally

Create a virtual environment and install the backend dependencies from the repository root:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r backend\requirements.txt
.\.venv\Scripts\python.exe -m uvicorn backend.main:app --reload --port 8000
```

In another terminal:

```powershell
cd frontend
npm ci
npm run dev
```

Open `http://127.0.0.1:5173`.

## Deploy to Render

The root `render.yaml` and `Dockerfile` configure a single web service that builds the frontend and serves it alongside the API.

1. In Render, choose **New → Blueprint**.
2. Connect `https://github.com/mahinNadir/OpenDocGen`.
3. Review and apply the `opendocgen` service.
4. Wait for the deploy to become live, then open its `onrender.com` URL. The `/api/health` endpoint is used for health checks.

The Render service may sleep while idle on its free plan. Uploaded documents and generated PDFs are processed in memory; do not commit private documents or credentials to this public repository.

## Temporary no-account deploy to Vercel

Vercel's temporary deployment flow can publish the FastAPI app and frontend without signing in or adding billing information. From the repository root, run:

```powershell
npx vercel@latest deploy --temporary
```

The CLI prints a temporary URL and a claim URL. Claim the project with a free Vercel account if you want to keep it. Temporary deployments can expire; see Vercel's [deploy-without-logging-in guide](https://vercel.com/docs/deployments/deploy-without-logging-in).
