# organizar.py — Automatic media organizer

A small Python script that runs in a Docker container and automatically moves
finished downloads into the right Plex library folders:

| Detected as | Destination |
|---|---|
| Book (`.epub`, `.pdf`, `.mobi`, `.azw3`, `.cbz`, `.cbr`) | `Books/` |
| TV episode (video with season/episode in the name) | `Series/<Series name> S<season>/` |
| Movie (any other video) | `Peliculas/` |

It sends Telegram notifications for every move and warns you when the disk is
running low on space.

## How it works

Every 60 seconds the script:

1. Scans `telegrambot2/completed` (and all its subfolders) for files.
2. Classifies each file by extension. For videos it uses
   [`guessit`](https://github.com/guessit-io/guessit) to read the title, season
   and episode from the file name.
3. Works out the destination folder and moves the file there.
4. Logs the result, sends a Telegram message and checks the free disk space.

### Folder layout

```
/mnt/plexmedia/
├── Books/
├── Peliculas/
├── Series/
│   ├── Mindhunter S01/
│   └── Caldas. El último barco S01/
├── telegrambot2/
│   ├── completed/      <- watched by the script
│   ├── incomplete/
│   └── images/
└── organizador/
    ├── organizar.py    <- the script
    └── README.md
```

### Series folders

The folder name is `<Title> S<season>` (for example `Las Kardashian S08`).
Before creating a folder, the script compares names ignoring case, accents and
punctuation, so an existing folder such as `Caldas. El último barco S01` is
reused instead of creating a duplicate like `Caldas El Último Barco S01`.

The log line for a series says whether a folder was created:

```
-> MOVED TO: /mnt/plexmedia/Series/Las Kardashian S08/... (carpeta NUEVA creada)
-> MOVED TO: /mnt/plexmedia/Series/Mindhunter S01/...     (carpeta ya existía)
```

If a series file has no detectable title or season, it is **not** moved and you
get a "revisar a mano" (review manually) notification.

## Safety features

- **Never overwrites.** If the destination file already exists, it is left
  untouched and you get a warning.
- **Waits for finished files.** Files modified less than 60 seconds ago are
  skipped (`MIN_ANTIGUEDAD`), so partial downloads are not moved.
- **Dry-run mode.** With `DRY_RUN = True` the script only prints what it would
  do.
- **Errors do not stop it.** Exceptions are caught, reported once, and the loop
  continues.
- **One notification per problem.** Warnings are sent once, not every minute.

## Notifications

Telegram messages are sent for:

| Event | Message |
|---|---|
| Script started | 🟢 Organizador iniciado + free space |
| File moved | 📚 / 🎬 / 📺 + destination + free space (series also say if the folder is new) |
| Already exists at destination | ⚠️ Not moved |
| Could not classify | 🔎 Review manually |
| Free space below 5 GB | ⚠️ Low disk space (sent once) |
| Free space back above 6 GB | ✅ Space recovered |
| Unexpected error | ❌ Error (sent once per distinct error) |

If `TELEGRAM_TOKEN` or `TELEGRAM_CHAT_ID` are missing, notifications are simply
disabled and the script keeps working.

## Configuration

Constants at the top of `organizar.py`:

| Name | Default | Meaning |
|---|---|---|
| `DRY_RUN` | `False` | `True` = only simulate, nothing is moved |
| `MIN_ANTIGUEDAD` | `60` | Seconds a file must be unmodified before moving it |
| `UMBRAL_GB` | `5` | Free-space threshold for the low-disk warning |
| `BASE` | `/mnt/plexmedia` | Root of the media library inside the container |
| `EXT_LIBROS` / `EXT_VIDEO` | see script | File extensions treated as books / videos |

Environment variables (set in the container, never hard-code them in the script):

| Variable | Meaning |
|---|---|
| `TELEGRAM_TOKEN` | Bot token from @BotFather |
| `TELEGRAM_CHAT_ID` | Your chat id (message the bot first, then open `https://api.telegram.org/bot<TOKEN>/getUpdates`) |

## Deployment (Portainer)

### 1. Build the image

**Images → Build a new image → Web editor**, name it `organizador:1`:

```dockerfile
FROM python:3.12-slim
RUN pip install --no-cache-dir guessit
WORKDIR /app
CMD ["python", "-u", "/app/organizar.py"]
```

The image only contains Python and `guessit`. The script itself lives on the
host so it can be edited without rebuilding.

### 2. Create the container

| Setting | Value |
|---|---|
| Name | `organizador` |
| Image | `organizador:1` |
| Volume 1 (bind) | host `/mnt/plexmedia` → container `/mnt/plexmedia` (read/write) |
| Volume 2 (bind) | host `/mnt/plexmedia/organizador` → container `/app` |
| Env | `TELEGRAM_TOKEN`, `TELEGRAM_CHAT_ID` |
| Restart policy | `Unless stopped` |

> In Portainer's volume form, make sure the host path and the container path are
> not swapped, and that the type is **Bind**, not *Volume*.

### 3. Check it

Open the container **Logs**. You should see `Organizador iniciado`, and a
Telegram message should arrive.

## Updating the script

1. Edit `/mnt/plexmedia/organizador/organizar.py`.
2. **Restart the container.** Python does not reload the file while running.

Keep a backup before big changes (for example `cp organizar.py organizar.py.bak`).

## Troubleshooting

| Symptom | Likely cause |
|---|---|
| `can't open file '/app/organizar.py'` | Volume 2 is missing or has host/container paths swapped |
| `Organizador iniciado` in the log but no Telegram message | Env vars missing, or the script was edited and the container not restarted |
| `no se pudo avisar por Telegram: ...` in the log | Wrong token or chat id, or you never pressed **Start** in the bot chat |
| `getUpdates` returns `"result":[]` | Send any message to the bot, then reload |
| Files stay in `completed` | Extension not in the lists, or file modified less than 60 s ago |
| A series ends up in a new folder with a slightly different name | Rename that folder once; the script will reuse it from then on |

## Known limitations

- Movies keep their original file name and are not placed in their own folder.
- Empty folders left in `completed` are not deleted.
- Files that are neither books nor videos (subtitles, `.nfo`, `.txt`, …) are
  ignored and stay in `completed`.
- Classification depends on the file name; badly named files may need manual
  handling.
- The free space shown is that of the filesystem containing `BASE`, which may
  not be the disk you expect if the library is on a different mount.
