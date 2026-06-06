# 🌊 OceanForge Comms Tool

AI-powered branded content generator. Paste text or upload a document, pick an output type and audience, and download a ready-to-use branded file in seconds.

---

## What it produces

| Output type | Format | Description |
|---|---|---|
| **Presentation** | `.pptx` | Multi-slide branded deck — stakeholder, internal, or conference |
| **Show & Tell** | `.pptx` | Sprint demo or technical showcase |
| **Report** | `.docx` | Structured written report from a Word template |
| **Infographic** | `.pptx` | Single-slide visual summary with stat callouts and chart |

---

## Quick start

**Requirements:** Docker or Podman with Compose.

```bash
# 1. Clone the repo
git clone <repo-url>
cd presentation_generator

# 2. Start all services
podman compose up        # or: docker compose up

# 3. Pull the AI model (first run only)
podman exec -it oceanforge-ollama ollama pull phi3.5

# 4. Open the app
#    Frontend  →  http://localhost:3000
#    API docs  →  http://localhost:8000/docs
```

To apply code or config changes without rebuilding:
```bash
podman compose restart backend
```

---

## How to use

1. **Select an output type** — Presentation, Show & Tell, Report, or Infographic.
2. **Choose an audience** — options change per output type.
3. **Select a template** — brand templates for PPTX outputs; report template for Word.
4. **Add content** — type or paste text, or upload a `.pdf`, `.docx`, or `.txt` file.
5. **Generate** — the AI structures your content and builds the file.
6. **Download** — click the download button when it appears.

Optional: add custom brand guidelines in the text field to steer tone and emphasis.

---

## Repo structure

```
presentation_generator/
├── docker-compose.yml          ← Defines ollama, backend, frontend services
│
├── backend/
│   ├── Dockerfile
│   ├── main.py                 ← FastAPI app entry point
│   ├── ai_generator.py         ← Ollama integration (phi3.5)
│   │
│   ├── api/
│   │   ├── generate.py         ← POST /api/generate — main generation endpoint
│   │   ├── admin.py            ← Template upload + /api/config
│   │   └── download.py         ← GET /api/download/{filename}
│   │
│   ├── utils/
│   │   ├── ppt_builder.py      ← Fills branded .pptx templates
│   │   ├── docx_builder.py     ← Populates Word report templates
│   │   ├── infographic_builder.py  ← Builds ocean-themed infographic from scratch
│   │   ├── prompt_builder.py   ← Loads and fills prompt templates
│   │   ├── config_loader.py    ← Reads YAML config files (LRU cached)
│   │   ├── brand_extractor.py  ← Extracts colours/fonts from uploaded .pptx
│   │   └── file_reader.py      ← Extracts text from PDF / DOCX / TXT uploads
│   │
│   ├── prompts/                ← One .txt prompt per output type
│   │   ├── presentation.txt
│   │   ├── show_and_tell.txt
│   │   ├── report.txt
│   │   └── infographic.txt
│   │
│   ├── config/
│   │   ├── app.yml             ← App name, AI model, max tokens
│   │   ├── output_types.yml    ← Output types, audiences, slide ranges
│   │   ├── slide_types.yml     ← Slide/section types and token schemas
│   │   └── brand_profile.yml   ← Saved brand profiles (auto-updated on upload)
│   │
│   ├── templates/              ← .pptx brand templates + .docx report templates
│   └── outputs/                ← Generated files (not committed)
│
└── frontend/
    ├── index.html
    ├── js/app.js               ← Vanilla JS — UI logic, API calls
    ├── styles/main.css
    └── nginx.conf
```

---

## How to add a brand template (PPTX)

Presentation and Show & Tell outputs use uploaded `.pptx` brand templates.

1. Open the app and click **Admin** (top right).
2. Enter a template name and your organisation name.
3. Upload your branded `.pptx` file.
4. The tool extracts colours and fonts automatically and saves a brand profile.

The template appears in the dropdown immediately — no restart needed.

**How templates are filled:** the AI returns a JSON structure with named tokens (`HEADING`, `BULLET_1`, etc.). The builder matches these to PowerPoint placeholders by index. Design your template with placeholder text boxes; the content replaces them at generation time.

---

## How to add a report template (DOCX)

Report output uses a `.docx` Word template for styles, margins, header, and footer.

1. Create your Word document with the heading and body styles you want.
2. Name the file with `report` in the filename (e.g. `annual_report.docx`).
3. Drop it into `backend/templates/`.
4. Restart the backend: `podman compose restart backend`.

The template appears in the Report dropdown automatically. Body content is cleared at generation time — only the styles, header, and footer are kept.

---

## How to add a new output type

The system is config-driven — no code changes needed for most additions:

1. **Add an entry** to `backend/config/output_types.yml` with `id`, `name`, `audiences`, and optionally `slide_range`.
2. **Add layout rules** to `backend/config/slide_types.yml` under `layout_rules:` using the same `id`.
3. **Add a prompt file** at `backend/prompts/<id>.txt` — copy an existing one as a starting point.
4. Restart the backend.

---

## Configuration

| File | What to change |
|---|---|
| `config/app.yml` | AI model, max tokens, temperature |
| `config/output_types.yml` | Output types, audiences, slide count ranges |
| `config/slide_types.yml` | Slide/section types, token schemas, layout rules |
| `prompts/<type>.txt` | AI instructions and JSON schema per output type |

To swap the AI model, edit `config/app.yml`:
```yaml
ai:
  ollama_model: "phi3.5"   # change to any model available in your Ollama instance
```

---

## Troubleshooting

**Podman Compose not found on Windows:**
```powershell
$env:PATH += ";C:\Users\<you>\AppData\Roaming\Python\Python314\Scripts"
```

**Changes not appearing after edit:**
- Python/YAML files are volume-mounted — `podman compose restart backend` is enough.
- Frontend JS/CSS — hard-refresh the browser (`Ctrl+Shift+R`).
- If you change `Dockerfile` or `requirements.txt` — full rebuild needed: `podman compose up --build`.

**AI generation fails:**
- Check Ollama is running: `http://localhost:8000/api/debug/ollama`
- Ensure the model is pulled: `podman exec -it oceanforge-ollama ollama pull phi3.5`

---

*OceanForge Institute — Internal Tool*
