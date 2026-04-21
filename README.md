# Local Knowledge Frontend

A Next.js + TypeScript frontend for testing local knowledge base workflows against the backend API.

## Run

```powershell
cd C:\Users\unif\source\repos\local-knowledge-frontend
npm run dev
```

Open:

```text
http://localhost:3000
```

For a production build:

```powershell
npm run build
npm run start
```

The backend CORS config must allow the frontend origin you use, such as `http://localhost:3000`.

## Auth

Paste a backend JWT in the Token field. The app sends it as:

```text
Authorization: Bearer <token>
```

You can get a token from the normal login response, or any valid backend JWT for your user.

## Flow

1. Enter backend URL, token, tenant ID, and model.
2. Click `Check Auth`.
3. Create a knowledge base.
4. Select a raw text/code file, `.md`, `.json`, `.csv`, `.tsv`, `.pdf`, `.docx`, `.xlsx`, or `.pptx` file.
5. Browser extracts text and chunks it, then uploads the chunks JSON body to the backend.
6. Click `Start Chat`.
7. Ask questions. The backend generates the query embedding from the user text.

## Raw File Support

The raw file path now supports:

- Plain text and common code/config files such as `.txt`, `.md`, `.js`, `.ts`, `.py`, `.java`, `.cs`, `.go`, `.rs`, `.html`, `.css`, `.xml`, `.yml`, and `.sql`
- Structured text such as `.json`, `.jsonl`, `.csv`, and `.tsv`
- PDF files: `.pdf`
- Modern Microsoft Office files: `.docx`, `.xlsx`, `.pptx` and macro-enabled `.docm`, `.xlsm`, `.pptm`

Legacy binary Office formats such as `.doc`, `.xls`, and `.ppt` are not parsed in the browser. Export those files to the modern XML-based formats before uploading.

Raw uploads are capped at `8 MB` total per batch. This frontend parses files and chunks them in the browser, so keeping each batch small avoids long main-thread stalls and tab freezes. The backend persists uploaded chunks as a JSON document.
