# AMKOBAR Backend

Flask API untuk format dokumen akademik menggunakan python-docx.

## Endpoint

### `GET /`
Health check.

### `POST /format`
Format dokumen Word sesuai profil kampus.

**Form data:**
- `file` — file `.docx` klien
- `profile` — JSON string profil format
- `output` — `docx` | `pdf` | `both`

**Contoh profile JSON:**
```json
{
  "font": "Times New Roman",
  "sizeIsi": 12,
  "sizeBab": 14,
  "sizeSub": 12,
  "sizeCover": 14,
  "spasi": "1.5",
  "marginAtas": 4.0,
  "marginBawah": 3.0,
  "marginKiri": 4.0,
  "marginKanan": 3.0,
  "indentParagraf": 1.25
}
```

## Deploy ke Railway

1. Push repo ini ke GitHub
2. Buka [railway.app](https://railway.app)
3. New Project → Deploy from GitHub repo → pilih `amkobar-backend`
4. Railway otomatis detect `railway.toml` dan install LibreOffice
5. Copy URL dari Railway → paste ke `AMKOBAR_Docs.html` sebagai `BACKEND_URL`
