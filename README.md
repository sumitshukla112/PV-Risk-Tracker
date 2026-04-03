# PV Risk Tracker

A lightweight PV risk tracker modeled on the reference app, built as a static frontend plus a small Python API.

## Run locally

```bash
python3 server.py
```

Then open [http://127.0.0.1:8000](http://127.0.0.1:8000).

## Storage modes

- Local mode: uses `data/risks.json`
- Shared mode: set `SUPABASE_URL` and `SUPABASE_SERVICE_ROLE_KEY` to use Supabase instead

## Render + Supabase

Use these environment variables in Render:

```bash
SUPABASE_URL=...
SUPABASE_SERVICE_ROLE_KEY=...
SUPABASE_TABLE=risks
```

Start command:

```bash
python3 server.py
```

## Supabase table

Create a table called `risks` with text columns for:

- `id`
- `title`
- `desc`
- `category`
- `owner`
- `mitigation`
- `status`
- `dueDate`
- `reg`
- `createdAt`
- `updatedAt`

And integer columns for:

- `likelihood`
- `impact`
- `progress`

Make `id` the primary key.

## Notes

- The API supports `GET`, `POST`, `PUT`, and `DELETE` on `/api/risks`.
- No external dependencies are required.
