import os
import sys

# No usage statistics sent from this app.
os.environ.setdefault("GRADIO_ANALYTICS_ENABLED", "False")
# As a .exe, keep workflow_api.json, history and images next to the program.
if getattr(sys, "frozen", False):
    os.chdir(os.path.dirname(sys.executable))

import gradio as gr
import json
import urllib.request
import urllib.parse
import websocket  # pip install websocket-client
import uuid
import io
import re
import random
import gc
import zipfile
import subprocess
from send2trash import send2trash
import time
from datetime import datetime
import shutil
import hashlib
import math
import urllib.error
import numpy as np
from PIL import Image, ImageDraw, ImageFilter, ImageFont

# Generate a unique client ID for this session
client_id = str(uuid.uuid4())

# --- HISTORY SYSTEM ---
HISTORY_DIR = "history_data"
HISTORY_FILE = os.path.join(HISTORY_DIR, "history.json")
MAX_HISTORY_VIEW = 10000
CANDIDATES_DIR = os.path.join(HISTORY_DIR, "candidates")
MAX_CANDIDATES = 30

# Candidate batches only live in memory for the current session, so anything left on disk is orphaned.
def clear_old_candidates():
    """Remove leftover candidate folders at start, except versions still waiting to be compared."""
    try:
        with open(os.path.join(HISTORY_DIR, "waiting_reviews.json"), encoding="utf-8") as f:
            keep = {os.path.basename(r["dir"]) for r in json.load(f)}
    except FileNotFoundError:
        keep = set()
    except (OSError, ValueError, KeyError, TypeError):
        return  # unreadable list: better to keep everything
    for name in os.listdir(CANDIDATES_DIR) if os.path.isdir(CANDIDATES_DIR) else []:
        if name not in keep:
            shutil.rmtree(os.path.join(CANDIDATES_DIR, name), ignore_errors=True)


clear_old_candidates()

# Regenerated/inpainted images are written over the SAME file path, so the browser keeps showing
# its cached copy. Display copies get a name that changes whenever the file changes.
VIEW_CACHE_DIR = os.path.join(HISTORY_DIR, "view_cache")
shutil.rmtree(VIEW_CACHE_DIR, ignore_errors=True)


def view_path(path):
    """Return a cache-busted copy of `path` for showing in the UI (original path if anything fails)."""
    if not path or not os.path.isfile(path):
        return path
    try:
        st = os.stat(path)
        ext = os.path.splitext(path)[1] or ".png"
        key = hashlib.md5(os.path.abspath(path).encode("utf-8")).hexdigest()[:10]
        dst = os.path.join(VIEW_CACHE_DIR, f"view_{key}_{st.st_mtime_ns}_{st.st_size}{ext}")
        if not os.path.exists(dst):
            os.makedirs(VIEW_CACHE_DIR, exist_ok=True)
            shutil.copy2(path, dst)
        return dst
    except Exception as e:
        print(f"[DEBUG] view_path fallback for {path}: {e}")
        return path


SETTINGS_FILE = os.path.join(HISTORY_DIR, "settings.json")
BATCH_STATE_FILE = os.path.join(HISTORY_DIR, "batch_state.json")
REVIEW_FILE = os.path.join(HISTORY_DIR, "waiting_reviews.json")  # batch versions not yet compared
BACKUP_DIR = os.path.join(HISTORY_DIR, "backups")
IMAGE_EXTENSIONS = (".png", ".jpg", ".jpeg", ".webp")


def read_json(path, default):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return default


def write_json(path, data):
    """Write to a temp file first, so a crash can't leave half a file behind."""
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp = f"{path}.{uuid.uuid4().hex[:6]}.tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=4)
    os.replace(tmp, path)


# Last used settings. Filled from disk at start and kept current by the UI.
CURRENT_SETTINGS = read_json(SETTINGS_FILE, {})


def describe_meta(entry):
    meta = entry.get("meta")
    if not meta:
        return "Seed and settings weren't recorded for this image (made with an older version)."
    lines = [
        f"KSampler seed: {meta.get('ks_seed')}   FaceDetailer seed: {meta.get('face_seed')}",
        f"LoRAs: {meta.get('loras') or '-'}",
        f"Triggers: {meta.get('triggers') or '-'}",
        f"Embeddings: {meta.get('embedding') or '-'}",
        f"Negative prompt: {meta.get('negative') or '-'}",
        f"Resize to 33%: {'yes' if meta.get('resize') else 'no'}   Saved: {meta.get('save_mode')}",
    ]
    if meta.get("inpainted"):
        lines.append("Inpainted afterwards: these values recreate the image from before inpainting.")
    return "\n".join(lines)


def safe_image_path(path):
    """A relative image path inside the app folder, or None. Used for files from a backup."""
    path = str(path or "").replace("\\", "/")
    if not path or path.startswith("/") or ":" in path or ".." in path.split("/"):
        return None
    if not path.lower().endswith(IMAGE_EXTENSIONS):
        return None
    root = os.path.realpath(".")
    return path if os.path.realpath(path).startswith(root + os.sep) else None


def is_old_image(name):
    stem, ext = os.path.splitext(name)
    return stem.lower().endswith("_old") and ext.lower() in IMAGE_EXTENSIONS


def browse_for_folder(current):
    """Open a Windows window inside the current folder (or the app's folder) to pick a (sub)folder."""
    if os.name != "nt":
        return current, "Folder browsing works on Windows only. Type the folder path instead."
    start = os.path.realpath((current or "").strip().strip('"') or ".")
    if not os.path.isdir(start):
        start = os.getcwd()
    # The file window (unlike the old folder tree) opens directly in InitialDirectory.
    # The start folder is passed as an environment variable, never as part of the script.
    script = (
        "[Console]::OutputEncoding = [System.Text.Encoding]::UTF8;"
        "Add-Type -AssemblyName System.Windows.Forms;"
        "$owner = New-Object System.Windows.Forms.Form -Property @{TopMost = $true};"
        "$dialog = New-Object System.Windows.Forms.OpenFileDialog;"
        "$dialog.Title = 'Open the folder you want to clean up, then click Open';"
        "$dialog.InitialDirectory = $env:CUPB_START_FOLDER;"
        "$dialog.Filter = 'Folders|*.folders_only';"
        "$dialog.CheckFileExists = $false;"
        "$dialog.FileName = 'Select this folder';"
        "if ($dialog.ShowDialog($owner) -eq 'OK') { [System.IO.Path]::GetDirectoryName($dialog.FileName) }"
    )
    try:
        result = subprocess.run(
            ["powershell", "-NoProfile", "-STA", "-Command", script],
            capture_output=True, encoding="utf-8", timeout=600,
            env=dict(os.environ, CUPB_START_FOLDER=start),
            creationflags=subprocess.CREATE_NO_WINDOW,
        )
    except (OSError, subprocess.TimeoutExpired) as e:
        return current, f"⚠️ Could not open the folder picker ({e}). Type the folder path instead."
    chosen = result.stdout.strip()
    return (chosen, "Folder chosen. Click 'Find _old Images'.") if chosen else (current, "No folder chosen.")


def find_old_images(folder):
    """List _old images in a folder and its subfolders. Nothing is deleted here."""
    folder = (folder or "").strip().strip('"') or "."  # empty means the app's own folder
    root = os.path.realpath(folder)
    if not os.path.isdir(root):
        return [], f"⚠️ Folder not found: {folder}"
    if os.path.dirname(root) == root:
        return [], "⚠️ Choose a folder, not a whole drive."
    found, size = [], 0
    for current, dirs, files in os.walk(root):
        # Don't follow links or junctions that lead somewhere else.
        dirs[:] = [d for d in dirs if os.path.normcase(os.path.realpath(os.path.join(current, d)))
                   == os.path.normcase(os.path.join(current, d))]
        for name in files:
            path = os.path.join(current, name)
            if is_old_image(name) and not os.path.islink(path):
                found.append(path)
                size += os.path.getsize(path)
    if not found:
        return [], f"No _old images in {root} or its subfolders."
    examples = "\n".join(os.path.relpath(p, root) for p in found[:15])
    more = f"\n... and {len(found) - 15} more" if len(found) > 15 else ""
    return found, f"Found {len(found)} _old images ({size / 1048576:.1f} MB) in {root}:\n{examples}{more}"


def delete_old_images(found, confirmed):
    """Move the images from the last search to the Recycle Bin."""
    if not found:
        return [], False, "⚠️ Click 'Find _old Images' first."
    if not confirmed:
        return found, False, f"⚠️ Tick the confirmation box to delete {len(found)} images."
    deleted, failed = 0, []
    for path in found:
        if not os.path.isfile(path) or not is_old_image(os.path.basename(path)):
            continue
        try:
            send2trash(path)
            deleted += 1
        except OSError as e:
            failed.append(f"{path}: {e}")
    message = f"✅ Moved {deleted} _old images to the Recycle Bin. Empty it to free the disk space."
    if failed:
        message += f"\n⚠️ {len(failed)} could not be deleted, for example {failed[0]}"
    return [], False, message


def create_backup(include_images):
    history = load_history()
    os.makedirs(BACKUP_DIR, exist_ok=True)
    zip_path = os.path.join(BACKUP_DIR, f"cupb_backup_{datetime.now():%Y%m%d_%H%M%S}.zip")
    added, missing = set(), 0
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("history.json", json.dumps(history, indent=4))
        z.writestr("settings.json", json.dumps(CURRENT_SETTINGS, indent=4))
        for entry in history:
            thumb = entry.get("thumb_path")
            if thumb and os.path.exists(thumb):
                z.write(thumb, "thumbs/" + os.path.basename(thumb))
            for path in (entry.get("saved_paths") or []) if include_images else []:
                safe = safe_image_path(path)
                if not safe or not os.path.exists(safe):
                    missing += 1
                elif safe not in added:
                    z.write(safe, "images/" + safe)
                    added.add(safe)
    note = f"✅ Backup made: {len(history)} history entries and {len(added)} full-size images."
    if missing:
        note += f" {missing} image files were missing or outside the app folder and are not included."
    return zip_path, note


def restore_backup(upload):
    """Add what's in a backup. Nothing is deleted and existing files are not overwritten."""
    if upload is None:
        return "⚠️ Choose a backup .zip first."
    try:
        with zipfile.ZipFile(getattr(upload, "name", upload)) as z:
            names = set(z.namelist())
            incoming = json.loads(z.read("history.json"))
            settings = json.loads(z.read("settings.json")) if "settings.json" in names else {}
            if not isinstance(incoming, list) or not all(isinstance(e, dict) for e in incoming):
                raise ValueError("history.json is not a history list")

            def extract(member, target):
                if member in names and not os.path.exists(target):
                    os.makedirs(os.path.dirname(target) or ".", exist_ok=True)
                    with z.open(member) as src, open(target, "wb") as dst:
                        shutil.copyfileobj(src, dst)

            history = load_history()
            if os.path.exists(HISTORY_FILE):
                shutil.copy2(HISTORY_FILE, os.path.join(HISTORY_DIR, "history_before_restore.json"))
            base = lambda p: str(p or "").replace("\\", "/").split("/")[-1]
            known = {base(e.get("thumb_path")) for e in history}
            added = 0
            for entry in incoming:
                name = base(entry.get("thumb_path"))
                if not re.fullmatch(r"thumb_[\w-]+\.jpg", name):
                    continue
                paths = [p for p in map(safe_image_path, entry.get("saved_paths") or []) if p]
                for path in paths:
                    extract("images/" + path, path)
                thumb = os.path.join(HISTORY_DIR, name)
                extract("thumbs/" + name, thumb)
                if name in known:
                    continue
                entry.update(thumb_path=thumb, saved_paths=paths,
                             full_image_path=paths[-1] if paths else None)
                history.append(entry)
                known.add(name)
                added += 1
            history.sort(key=lambda e: entry_created(e) or 0, reverse=True)
            save_history(history)
            if isinstance(settings, dict) and settings:
                CURRENT_SETTINGS.update(settings)
                write_json(SETTINGS_FILE, CURRENT_SETTINGS)
    except (OSError, KeyError, ValueError, TypeError, AttributeError, zipfile.BadZipFile) as e:
        return f"⚠️ This backup could not be restored: {e}"
    return f"✅ Restored: {added} history entries added, and your settings."


def load_history():
    if not os.path.exists(HISTORY_FILE):
        return []
    try:
        with open(HISTORY_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception as e:
        print(f"[DEBUG] Failed to load history: {e}")
        return []


def save_history(history_list):
    os.makedirs(HISTORY_DIR, exist_ok=True)
    try:
        write_json(HISTORY_FILE, history_list)
    except Exception as e:
        print(f"[DEBUG] Failed to save history: {e}")


def create_and_save_thumbnail(img, prompt, title="", saved_paths=None):
    if img is None:
        return None
    os.makedirs(HISTORY_DIR, exist_ok=True)

    thumb = img.copy()
    thumb.thumbnail((416, 608), Image.LANCZOS)

    # Use timestamp in the physical filename to bypass browser and disk caching safely
    thumb_filename = f"thumb_{uuid.uuid4().hex[:8]}_{int(time.time() * 1000)}.jpg"
    thumb_path = os.path.join(HISTORY_DIR, thumb_filename)

    if thumb.mode in ("RGBA", "P"):
        thumb = thumb.convert("RGB")

    thumb.save(thumb_path, format="JPEG", quality=88)

    full_image_path = None
    if saved_paths and len(saved_paths) > 0:
        full_image_path = saved_paths[-1]

    return {
        "thumb_path": thumb_path,
        "title": title or "",
        "prompt": prompt,
        "saved_paths": saved_paths or [],
        "full_image_path": full_image_path,
        "created": time.time(),
        "meta": img.info.get("cupb_meta")
    }


def _missing_placeholder_path():
    os.makedirs(HISTORY_DIR, exist_ok=True)
    path = os.path.join(HISTORY_DIR, "missing_placeholder.jpg")
    if not os.path.exists(path):
        Image.new("RGB", (416, 608), (60, 60, 60)).save(path, format="JPEG", quality=80)
    return path


def rebuild_missing_thumbnail(item):
    """A history entry whose thumbnail file vanished: rebuild it from the full image if possible."""
    for src in reversed(item.get("saved_paths") or []):
        if src and os.path.exists(src):
            try:
                with Image.open(src) as im:
                    im.load()
                    rebuilt = create_and_save_thumbnail(
                        im, item.get("prompt", ""), item.get("title", ""), item.get("saved_paths")
                    )
                if rebuilt:
                    return rebuilt["thumb_path"]
            except Exception as e:
                print(f"[DEBUG] Could not rebuild thumbnail from {src}: {e}")
    return None


# --- HISTORY GROUPS (date/time bars) ---
def keep_group(new_entry, old_entry):
    """A re-run, applied candidate or revert stays under the bar it was first generated in."""
    for key in ("created", "batch_id"):
        if old_entry.get(key):
            new_entry[key] = old_entry[key]
    if new_entry.get("meta"):
        new_entry["prev_meta"] = old_entry.get("meta")
    else:
        new_entry["meta"], new_entry["prev_meta"] = old_entry.get("meta"), old_entry.get("prev_meta")
    return new_entry


def entry_created(item):
    """Creation time of an entry. Older entries get it from the thumbnail name or file date."""
    if item.get("created"):
        return item["created"]
    thumb = item.get("thumb_path") or ""
    match = re.search(r"_(\d{13})\.jpg$", thumb)
    if match:
        return int(match.group(1)) / 1000
    for path in [thumb] + list(item.get("saved_paths") or []):
        if path and os.path.exists(path):
            return os.path.getmtime(path)
    return None


def history_group_labels(history_list):
    """One label per entry. Each batch run is a group; other images are grouped per day."""
    def group_key(item):
        if item.get("batch_id"):
            return item["batch_id"]
        created = item.get("created")
        return datetime.fromtimestamp(created).date() if created else None

    labels = []
    start = 0
    group_number = 0
    while start < len(history_list):
        key = group_key(history_list[start])
        end = start + 1
        while end < len(history_list) and group_key(history_list[end]) == key:
            end += 1
        group = history_list[start:end]
        times = [e["created"] for e in group if e.get("created")]
        text = "Unknown date"
        if times:
            first = datetime.fromtimestamp(min(times))
            text = f"📅 {first:%a} {first.day} {first:%b %Y}"
            if group[0].get("batch_id"):
                text += f" · {first:%H:%M} · Batch"
        text += f" · {len(group)} image{'s' if len(group) != 1 else ''}"
        # Invisible marker so two neighbouring groups never have identical labels.
        labels += [text + "\u200b" * (group_number % 2)] * len(group)
        group_number += 1
        start = end
    return labels


def history_groups(history_list):
    """{dropdown label: [entries]} for every whole day and every batch run, newest first."""
    days, batches = {}, {}
    for item in history_list:
        created = item.get("created")
        if not created:
            continue
        days.setdefault(datetime.fromtimestamp(created).date(), []).append(item)
        if item.get("batch_id"):
            batches.setdefault(item["batch_id"], []).append(item)
    groups = {}
    for day in sorted(days, reverse=True):
        entries = days[day]
        groups[f"Whole day · {day:%a} {day.day} {day:%b %Y} ({len(entries)} images)"] = entries
        for batch in batches.values():
            first = datetime.fromtimestamp(min(e["created"] for e in batch))
            if first.date() == day:
                groups[f"    Batch · {first.day} {first:%b %Y} {first:%H:%M:%S} ({len(batch)} images)"] = batch
    return groups


def replace_in_group(group_label, find_str, replace_str, case_sensitive, whole_word):
    """Replace a word in the saved prompts of one day or batch. Images are not changed."""
    history = load_history()
    entries = history_groups(history).get(group_label)
    if not entries:
        return "⚠️ Choose a day or batch first (the list updates when the history changes)."
    if not find_str:
        return "⚠️ Please specify text to find."
    changes = []
    for item in entries:
        updated, _ = replace_text_in_prompt(item.get("prompt", ""), find_str, replace_str, case_sensitive, whole_word)
        if updated != item.get("prompt", ""):
            changes.append((item, updated))
    if not changes:
        return f"⚠️ '{find_str}' was not found in any of the {len(entries)} prompts."
    if os.path.exists(HISTORY_FILE):
        shutil.copy2(HISTORY_FILE, os.path.join(HISTORY_DIR, "history_before_replace.json"))
    for item, updated in changes:
        item["prompt"] = updated
    save_history(history)
    return (f"✅ Changed {len(changes)} of {len(entries)} prompts. The images stay the same until you re-run them.")


def format_history_for_gallery(history_list, limit=MAX_HISTORY_VIEW):
    # IMPORTANT: one gallery tile per history entry, always. The gallery's click index is used as an
    # index into history_list, so silently skipping an entry (e.g. missing thumbnail file) would
    # shift every later tile onto the wrong entry.
    trimmed = history_list[:limit] if limit else history_list
    output = []
    changed = False
    for item in trimmed:
        if not item.get("created"):
            created = entry_created(item)
            if created:
                item["created"] = created
                changed = True
    for item, label in zip(trimmed, history_group_labels(trimmed)):
        path = item.get("thumb_path", "")
        if not (path and os.path.exists(path)):
            rebuilt = rebuild_missing_thumbnail(item)
            if rebuilt:
                item["thumb_path"] = rebuilt
                path = rebuilt
                changed = True
            else:
                path = _missing_placeholder_path()
        output.append((path, label))
    if changed:
        save_history(history_list)
    return output


def on_history_selected(evt: gr.SelectData, history_list):
    if not history_list or evt.index >= len(history_list):
        return "", "", None, None, "No file selected."

    entry = history_list[evt.index]
    title = entry.get("title", "")
    prompt = entry.get("prompt", "")

    full_path = entry.get("full_image_path")
    if not full_path and entry.get("saved_paths"):
        full_path = entry["saved_paths"][-1]

    if not full_path or not os.path.exists(full_path):
        full_path = entry.get("thumb_path")

    filename_display = f"📁 {full_path}" if full_path else "No path recorded."

    print(f"\n[DEBUG HISTORY SELECT] Index: {evt.index} | Title: '{title}'")
    print(f"[DEBUG HISTORY SELECT] Target file path: {full_path}")

    return title, prompt, evt.index, view_path(full_path), filename_display


def show_latest_prompt(evt: gr.SelectData, latest_list):
    if latest_list and evt.index < len(latest_list):
        item = latest_list[evt.index]
        title = item[2] if len(item) > 2 else ""
        prompt = item[1]
        return title, prompt
    return "", "No prompt data found."


# --- PARSING HELPERS ---
def parse_prompts_input(raw_text):
    if not raw_text or not raw_text.strip():
        return []

    label_pattern = r'(?:^|\n)([^\n:]+?\([^)]+\):|[^\n:]+:)\s*\n'
    matches = list(re.finditer(label_pattern, raw_text))

    if matches:
        prompts = []
        for i, match in enumerate(matches):
            label_text = match.group(1).strip()
            start = match.end()
            end = matches[i + 1].start() if i + 1 < len(matches) else len(raw_text)
            content = raw_text[start:end].strip()
            if content:
                prompts.append((label_text, content))
        if prompts:
            return prompts

    raw_blocks = [p.strip() for p in re.split(r'\n\s*\n', raw_text) if p.strip()]
    cleaned = []
    for block in raw_blocks:
        lines = block.splitlines()
        if len(lines) > 1 and lines[0].strip().endswith(":"):
            label_text = lines[0].strip()
            content = "\n".join(lines[1:]).strip()
        else:
            label_text = ""
            content = block.strip()
        if content:
            cleaned.append((label_text, content))

    return cleaned


# --- COMFY-UI & FILE HELPERS ---
def queue_prompt(prompt_workflow, server_address):
    p = {"prompt": prompt_workflow, "client_id": client_id}
    data = json.dumps(p).encode("utf-8")
    req = urllib.request.Request(f"http://{server_address}/prompt", data=data)
    with urllib.request.urlopen(req) as resp:
        return json.loads(resp.read())


def interrupt_comfy(server_address):
    try:
        print("[DEBUG] Sending interrupt signal to ComfyUI...")
        req = urllib.request.Request(f"http://{server_address}/interrupt", data=b"", method="POST")
        with urllib.request.urlopen(req):
            pass
        return "🛑 Generation interrupted and stopped."
    except Exception as e:
        print(f"[DEBUG ERROR] Interrupt failed: {e}")
        return f"⚠️ Could not send interrupt request: {e}"


def get_image(filename, subfolder, folder_type, server_address):
    data = {"filename": filename, "subfolder": subfolder, "type": folder_type}
    url_values = urllib.parse.urlencode(data)
    with urllib.request.urlopen(f"http://{server_address}/view?{url_values}") as response:
        return response.read()


def get_history(prompt_id, server_address):
    with urllib.request.urlopen(f"http://{server_address}/history/{prompt_id}") as response:
        return json.loads(response.read())


def get_next_filename(save_dir, base_name, suffix=""):
    search_dir = save_dir if save_dir else "."
    os.makedirs(search_dir, exist_ok=True)

    counter = 1
    while True:
        filename = f"{base_name}_{counter}{suffix}.png"
        if not os.path.exists(os.path.join(search_dir, filename)):
            return filename
        counter += 1


def unload_models(server_address):
    try:
        req = urllib.request.Request(
            f"http://{server_address}/free",
            data=json.dumps({"unload_models": True, "free_memory": True}).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(req):
            pass
        gc.collect()
        return "✅ Models unloaded and memory freed successfully."
    except Exception as e:
        return f"❌ Failed to unload: {e}"


def process_and_save_image(image_data, base_filename, save_dir, apply_resize, custom_name="", do_save=True, suffix="", direct_filepath=None):
    img = Image.open(io.BytesIO(image_data))

    if apply_resize:
        w, h = img.size
        if w % 3 == 0 and h % 3 == 0:
            new_width = w // 3
            new_height = h // 3
        else:
            new_width = round(w / 3)
            new_height = round(h / 3)
        img = img.resize((new_width, new_height), Image.LANCZOS)

    save_path = None
    if do_save:
        if direct_filepath:
            save_path = direct_filepath
            os.makedirs(os.path.dirname(save_path) or ".", exist_ok=True)
        else:
            if custom_name.strip():
                final_filename = get_next_filename(save_dir, custom_name.strip(), suffix)
            else:
                final_filename = base_filename

            if save_dir:
                os.makedirs(save_dir, exist_ok=True)
                save_path = os.path.join(save_dir, final_filename)
            else:
                save_path = final_filename

        img.save(save_path)
        print(f"[DEBUG SAVE] File saved to: {save_path}")

    return img, save_path


def resolve_seed(seed_val):
    if seed_val is None or int(seed_val) == -1:
        return random.randint(1, 1125899906842624)
    return int(seed_val)


def next_seed_for_control(current_seed, control):
    if control == "randomize":
        return -1
    elif control == "increment":
        return current_seed + 1
    elif control == "decrement":
        return max(0, current_seed - 1)
    else:
        return current_seed


def build_batch_url_list(items, batch_prefix, custom_filename, save_mode, character_name, base_url, start_number=1):
    errors = []
    if not custom_filename.strip():
        errors.append("No custom filename set — filenames are unpredictable without one.")
    if not character_name.strip():
        errors.append("No character name set in settings.")
    if not base_url.strip():
        errors.append("No base URL set in settings.")
    if not batch_prefix.strip():
        errors.append("No batch folder prefix set — folder names cannot be determined.")

    if errors:
        return "⚠️ Cannot generate URLs:\n" + "\n".join(f"  • {e}" for e in errors)

    name = custom_filename.strip()
    char = character_name.strip()
    url_base = base_url.rstrip("/")

    predicted_filename = f"{name}_2.png" if save_mode == "Save Both" else f"{name}_1.png"

    lines = []
    for i in range(len(items)):
        folder = f"{batch_prefix.strip()}{start_number + i}"
        url = f"{url_base}/{char}/{folder}/{predicted_filename}"
        lines.append(f"![]({url})")

    return "\n".join(lines)


def save_batch_url_list(url_text):
    os.makedirs(HISTORY_DIR, exist_ok=True)
    filename = f"batch_urls_{uuid.uuid4().hex[:8]}.txt"
    path = os.path.join(HISTORY_DIR, filename)
    try:
        with open(path, "w", encoding="utf-8") as f:
            f.write(url_text)
        print(f"[DEBUG] Saved batch URLs to: {path}")
    except Exception as e:
        print(f"[DEBUG ERROR] Failed to save batch URLs: {e}")


def create_batch_zip(saved_paths):
    valid_paths = [p for p in saved_paths if p and os.path.exists(p)]
    if not valid_paths:
        return None, "⚠️ No generated images found on disk to package into a zip."

    os.makedirs(HISTORY_DIR, exist_ok=True)
    zip_filename = f"batch_export_{int(time.time())}_{uuid.uuid4().hex[:6]}.zip"
    zip_filepath = os.path.join(HISTORY_DIR, zip_filename)

    with zipfile.ZipFile(zip_filepath, "w", zipfile.ZIP_DEFLATED) as zipf:
        for path in valid_paths:
            zipf.write(path, arcname=os.path.basename(path))

    return zip_filepath, f"✅ Created archive with {len(valid_paths)} images: {zip_filename}"


# --- PROMPT HELPER UTILITIES ---
def append_tag_to_text(current_text, tag):
    current = (current_text or "").strip()
    tag_clean = tag.strip().rstrip(",")
    if not current:
        return tag_clean
    tags = [t.strip() for t in current.split(",") if t.strip()]
    if tag_clean not in tags:
        return f"{current}, {tag_clean}"
    return current


def prepend_quality_tags(current_text, quality_choice):
    presets = {
        "Illustrious Default": "masterpiece, best quality, very aesthetic, absurdres",
        "Illustrious Cinematic": "masterpiece, best quality, very aesthetic, absurdres, cinematic lighting, detailed background",
        "Illustrious Minimal": "masterpiece, newest, aesthetic",
    }
    prefix = presets.get(quality_choice, "")
    current = (current_text or "").strip()
    if not prefix:
        return current
    if not current:
        return prefix
    return f"{prefix}, {current}"


def replace_text_in_prompt(current_text, find_str, replace_str, case_sensitive, whole_word=False):
    if not current_text:
        return "", "⚠️ Prompt is currently empty."
    if not find_str:
        return current_text, "⚠️ Please specify text to find."

    flags = 0 if case_sensitive else re.IGNORECASE
    escaped_find = re.escape(find_str)
    if whole_word:
        # "table" must not match inside "vegetable" or "tablet".
        escaped_find = rf"(?<!\w){escaped_find}(?!\w)"
    matches = len(re.findall(escaped_find, current_text, flags=flags))

    if matches == 0:
        return current_text, f"⚠️ '{find_str}' not found in the current prompt."

    updated_text = re.sub(escaped_find, lambda _: replace_str, current_text, flags=flags)
    return updated_text, f"✅ Replaced {matches} occurrence(s) of '{find_str}'."


# --- CORE GENERATION LOGIC ---
def run_comfy_generation(
    positive_prompt, server_address, workflow_file, prompt_node_id,
    embedding_string, lora_string, lora_triggers,
    ksampler_seed, face_seed,
    resize_image=False, save_mode="Save Both", save_folder="",
    custom_filename="", progress_obj=None, step_prefix="",
    base_prog=0.0, chunk_prog=1.0, direct_filepaths=None, node_overrides=None
):
    def set_prog(fraction, text):
        if progress_obj is not None:
            absolute_progress = base_prog + (fraction * chunk_prog)
            progress_obj(absolute_progress, desc=text)

    print("\n" + "=" * 60)
    print(f"[DEBUG COMFY ENGINE] Starting run: {step_prefix or 'Single/Rerun'}")
    print(f"[DEBUG COMFY ENGINE] Workflow file: {workflow_file}")
    print(f"[DEBUG COMFY ENGINE] Server address: {server_address}")
    print(f"[DEBUG COMFY ENGINE] Raw LoRA String received: '{lora_string}'")
    print(f"[DEBUG COMFY ENGINE] Raw LoRA Triggers received: '{lora_triggers}'")

    set_prog(0.0, f"{step_prefix}Initializing workflow...")
    yield None, None, f"{step_prefix}Initializing workflow...", []

    try:
        with open(workflow_file, "r", encoding="utf-8") as f:
            workflow = json.load(f)
    except FileNotFoundError:
        err = f"Error: '{workflow_file}' not found."
        print(f"[DEBUG ERROR] {err}")
        yield None, None, err, []
        return

    cleaned_triggers = re.sub(r'<lora:[^>]+>', '', lora_triggers or "").strip()
    cleaned_triggers = re.sub(r'\s{2,}', ' ', cleaned_triggers).strip(', ')

    if cleaned_triggers:
        positive_prompt = positive_prompt.strip()
        if not positive_prompt.endswith(","):
            positive_prompt += ","
        positive_prompt += " " + cleaned_triggers

    print(f"[DEBUG COMFY ENGINE] Final Positive Prompt (Node {prompt_node_id}):\n  -> {positive_prompt}")

    if prompt_node_id in workflow and "string" in workflow[prompt_node_id]["inputs"]:
        workflow[prompt_node_id]["inputs"]["string"] = positive_prompt
    else:
        err = f"Error: Node ID '{prompt_node_id}' not found in workflow."
        print(f"[DEBUG ERROR] {err}")
        yield None, None, err, []
        return

    if "122" in workflow and "string" in workflow["122"]["inputs"]:
        workflow["122"]["inputs"]["string"] = embedding_string
        print(f"[DEBUG COMFY ENGINE] Embedding String (Node 122): '{embedding_string}'")

    if "115" in workflow and "inputs" in workflow["115"]:
        workflow["115"]["inputs"]["string_2"] = ""

    negative = str(CURRENT_SETTINGS.get("negative") or "").strip()
    if negative:
        inputs = workflow.get("7", {}).get("inputs", {})
        if "text" not in inputs:
            err = "Error: the negative prompt needs node '7' with a text input in the workflow. Clear the box to generate without it."
            yield None, None, err, []
            return
        existing = inputs["text"]
        inputs["text"] = f"{existing}, {negative}" if isinstance(existing, str) and existing.strip() else negative

    sent_negative = workflow.get("7", {}).get("inputs", {}).get("text", "(no node 7 text found)")
    print(f"[DEBUG COMFY ENGINE] Final Negative Prompt (Node 7):\n  -> {sent_negative}")

    for (node, field), value in (node_overrides or {}).items():
        if field not in workflow.get(node, {}).get("inputs", {}):
            yield None, None, f"Error: the workflow has no '{field}' setting in node {node}.", []
            return
        workflow[node]["inputs"][field] = value

    lora_files = [(f"{name}.safetensors", strength) for name, strength in parse_loras(lora_string)]

    current_model = ["4", 0]
    current_clip = ["19", 0]

    for idx, (lora_file, strength) in enumerate(lora_files):
        loader_node_id = f"dynamic_lora_{idx+1}"
        workflow[loader_node_id] = {
            "inputs": {
                "lora_name": lora_file,
                "strength_model": strength,
                "strength_clip": strength,
                "model": current_model,
                "clip": current_clip
            },
            "class_type": "LoraLoader",
            "_meta": {"title": f"Dynamic LoraLoader {idx+1}"}
        }
        current_model = [loader_node_id, 0]
        current_clip = [loader_node_id, 1]
        print(f"[DEBUG PIPELINE] Injected standard LoraLoader '{loader_node_id}' for file: {lora_file}")

    workflow.pop("56", None)
    workflow.pop("55", None)

    if "96" in workflow and "inputs" in workflow["96"]:
        workflow["96"]["inputs"]["model"] = current_model
    if "7" in workflow and "inputs" in workflow["7"]:
        workflow["7"]["inputs"]["clip"] = current_clip
    if "103" in workflow and "inputs" in workflow["103"]:
        workflow["103"]["inputs"]["clip"] = current_clip

    print(f"[DEBUG PIPELINE] Downstream model routed from: {current_model}")
    print(f"[DEBUG PIPELINE] Downstream clip routed from: {current_clip}")

    if "98" in workflow and "inputs" in workflow["98"] and "seed" in workflow["98"]["inputs"]:
        workflow["98"]["inputs"]["seed"] = ksampler_seed
        print(f"[DEBUG COMFY ENGINE] Node 98 (KSampler) seed set to: {ksampler_seed}")

    if "99" in workflow and "inputs" in workflow["99"] and "seed" in workflow["99"]["inputs"]:
        workflow["99"]["inputs"]["seed"] = face_seed
        print(f"[DEBUG COMFY ENGINE] Node 99 (FaceDetailer) seed set to: {face_seed}")

    ws = websocket.WebSocket()
    try:
        ws_url = f"ws://{server_address}/ws?clientId={client_id}"
        print(f"[DEBUG COMFY ENGINE] Connecting to websocket: {ws_url}")
        ws.connect(ws_url)

        queue_res = queue_prompt(workflow, server_address)
        prompt_id = queue_res.get("prompt_id")
        print(f"[DEBUG COMFY ENGINE] Job queued successfully! Prompt ID: {prompt_id}")

        last_preview_img = None
        last_fraction = 0.05
        last_step_text = f"{step_prefix}Prompt queued! Waiting..."

        set_prog(last_fraction, last_step_text)
        yield last_preview_img, None, last_step_text, []

        while True:
            out = ws.recv()
            if isinstance(out, str):
                message = json.loads(out)
                msg_type = message.get("type")

                if msg_type == "progress":
                    data = message["data"]
                    current_step = data["value"]
                    max_step = data["max"]
                    last_fraction = 0.1 + (0.8 * (current_step / max_step))
                    last_step_text = f"{step_prefix}Sampling: Step {current_step} of {max_step}"
                    set_prog(last_fraction, last_step_text)
                    yield last_preview_img, None, last_step_text, []

                elif msg_type == "executing":
                    data = message["data"]
                    curr_node = data.get("node")
                    curr_prompt = data.get("prompt_id")
                    if curr_node:
                        print(f"[DEBUG COMFY ENGINE] Executing Node: {curr_node}")
                    if curr_node is None and curr_prompt == prompt_id:
                        print(f"[DEBUG COMFY ENGINE] Execution completed for Prompt ID: {prompt_id}")
                        break

            elif isinstance(out, bytes):
                if len(out) > 8:
                    try:
                        last_preview_img = Image.open(io.BytesIO(out[8:]))
                        set_prog(last_fraction, last_step_text)
                        yield last_preview_img, None, last_step_text, []
                    except Exception:
                        pass

        last_step_text = f"{step_prefix}Downloading & Processing final images..."
        set_prog(0.95, last_step_text)
        yield last_preview_img, None, last_step_text, []

        print("[DEBUG COMFY ENGINE] Fetching history output from ComfyUI...")
        history_response = get_history(prompt_id, server_address)
        history = history_response.get(prompt_id, {})
        print(f"[DEBUG COMFY ENGINE] Available output nodes in history: {list(history.get('outputs', {}).keys())}")

    except Exception as e:
        print(f"[DEBUG ERROR] Exception occurred during generation: {e}")
        import traceback
        traceback.print_exc()
        yield None, None, f"Error: {e}", []
        return
    finally:
        try:
            ws.close()
            print("[DEBUG COMFY ENGINE] Websocket closed.")
        except Exception:
            pass

    image_base = None
    image_detailed = None
    saved_files = []

    save_base_to_disk = save_mode in ["Save Both", "Save Base Only"]
    save_detailed_to_disk = save_mode in ["Save Both", "Save FaceDetailer Only"]

    direct_base_path = direct_filepaths[0] if (direct_filepaths and len(direct_filepaths) > 0) else None
    direct_det_path = direct_filepaths[-1] if (direct_filepaths and len(direct_filepaths) > 1) else (direct_filepaths[0] if direct_filepaths else None)

    if "112" in history.get("outputs", {}):
        node_output = history["outputs"]["112"]
        if "images" in node_output:
            img_info = node_output["images"][0]
            img_data = get_image(img_info["filename"], img_info["subfolder"], img_info["type"], server_address)
            image_base, p_base = process_and_save_image(
                img_data, f"upscaled_base_{prompt_id[:8]}.png", save_folder, resize_image,
                custom_name=custom_filename, do_save=save_base_to_disk, suffix="",
                direct_filepath=direct_base_path
            )
            if p_base:
                saved_files.append(p_base)

    if "72" in history.get("outputs", {}):
        node_output = history["outputs"]["72"]
        if "images" in node_output:
            img_info = node_output["images"][0]
            img_data = get_image(img_info["filename"], img_info["subfolder"], img_info["type"], server_address)
            image_detailed, p_det = process_and_save_image(
                img_data, f"upscaled_detailed_{prompt_id[:8]}.png", save_folder, resize_image,
                custom_name=custom_filename, do_save=save_detailed_to_disk, suffix="",
                direct_filepath=direct_det_path
            )
            if p_det:
                saved_files.append(p_det)

    meta = {
        "ks_seed": ksampler_seed, "face_seed": face_seed, "loras": lora_string or "",
        "triggers": lora_triggers or "", "embedding": embedding_string or "",
        "negative": negative, "resize": bool(resize_image), "save_mode": save_mode,
    }
    for result in (image_base, image_detailed):
        if result is not None:
            result.info["cupb_meta"] = meta

    status = "Success! Generation complete." if (image_base or image_detailed) else "Finished, but missing image outputs."
    print(f"[DEBUG COMFY ENGINE] Finished job with status: '{status}'")
    print("=" * 60 + "\n")
    yield image_base, image_detailed, status, saved_files


# --- WRAPPER FUNCTIONS FOR UI ---
def generate_single(
    prompt, server_address, workflow_file, prompt_node_id,
    embedding_string, lora_string, lora_triggers,
    resize_checkbox, save_mode_radio, custom_filename_input,
    ksampler_seed_val, ksampler_seed_control,
    face_seed_val, face_seed_control,
    history_list, progress=gr.Progress()
):
    current_history = list(history_list)
    latest_results = []
    last_base = None
    last_det = None
    saved_paths = []

    current_ksampler_seed = resolve_seed(ksampler_seed_val)
    current_face_seed = resolve_seed(face_seed_val)

    yield (
        None, None, "Starting generation...",
        gr.skip(), gr.skip(),
        gr.update(visible=True), gr.skip(), gr.skip(),
        current_ksampler_seed, current_face_seed
    )

    for preview_base, preview_det, status, paths in run_comfy_generation(
        prompt, server_address, workflow_file, prompt_node_id,
        embedding_string, lora_string, lora_triggers,
        current_ksampler_seed, current_face_seed,
        resize_image=resize_checkbox, save_mode=save_mode_radio,
        save_folder="", custom_filename=custom_filename_input,
        progress_obj=progress
    ):
        if preview_base is not None:
            last_base = preview_base
        if preview_det is not None:
            last_det = preview_det
        if paths:
            saved_paths = paths

        yield (
            last_base, last_det, status,
            gr.skip(), gr.skip(),
            gr.skip(), gr.skip(), gr.skip(),
            gr.skip(), gr.skip()
        )

    best_img = last_det if last_det else last_base
    if best_img:
        latest_results.append((best_img, prompt, ""))
        new_entry = create_and_save_thumbnail(best_img, prompt, title="", saved_paths=saved_paths)
        if new_entry:
            current_history.insert(0, new_entry)
            save_history(current_history)

    next_ksampler_seed = next_seed_for_control(current_ksampler_seed, ksampler_seed_control)
    next_face_seed = next_seed_for_control(current_face_seed, face_seed_control)

    gc.collect()

    yield (
        last_base, last_det, status,
        current_history, format_history_for_gallery(current_history),
        gr.update(visible=True), latest_results,
        [(item[0], "") for item in latest_results],
        next_ksampler_seed, next_face_seed
    )


def generate_batch(
    prompts_text, server_address, workflow_file, prompt_node_id,
    embedding_string, lora_string, lora_triggers,
    resize_checkbox, save_mode_radio, batch_prefix_input, custom_filename_input,
    ksampler_seed_val, ksampler_seed_control,
    face_seed_val, face_seed_control,
    character_name, base_url, start_number_val,
    history_list, progress=gr.Progress(), resume=None
):
    parsed_items = resume["items"] if resume else parse_prompts_input(prompts_text)
    try:
        start_number = int(start_number_val) if start_number_val is not None else 1
    except (TypeError, ValueError):
        start_number = 1
    start_number = max(0, start_number)

    if not parsed_items:
        yield (
            None, None, "No prompts found! Please enter valid prompts.",
            gr.skip(), gr.skip(),
            gr.update(visible=False), gr.skip(), gr.skip(),
            ksampler_seed_val, face_seed_val, "", []
        )
        return

    total = len(parsed_items)
    last_base = None
    last_det = None
    current_history = list(history_list)
    latest_results = []
    all_batch_saved_paths = []
    batch_id = uuid.uuid4().hex
    finished = set()

    current_ksampler_seed = resolve_seed(ksampler_seed_val)
    current_face_seed = resolve_seed(face_seed_val)
    if resume:
        batch_id = resume["batch_id"]
        finished = set(resume["finished"])
        all_batch_saved_paths = list(resume["saved_paths"])

    versions = resume.get("versions", 1) if resume else int(CURRENT_SETTINGS.get("batch_versions") or 1)
    state = {
        "versions": versions,
        "batch_id": batch_id, "items": [list(x) for x in parsed_items], "finished": sorted(finished),
        "saved_paths": all_batch_saved_paths,
        "args": [server_address, workflow_file, prompt_node_id, embedding_string, lora_string,
                 lora_triggers, resize_checkbox, save_mode_radio, batch_prefix_input,
                 custom_filename_input, current_ksampler_seed, ksampler_seed_control,
                 current_face_seed, face_seed_control, character_name, base_url, start_number],
    }
    write_json(BATCH_STATE_FILE, state)

    yield (
        None, None, f"Initializing Batch of {total} prompts...",
        gr.skip(), gr.skip(),
        gr.update(visible=True), gr.skip(), gr.skip(),
        current_ksampler_seed, current_face_seed, "", []
    )

    for i, (title, prompt) in enumerate(parsed_items):
        if i in finished:
            continue
        last_base = last_det = None  # never reuse the previous prompt's image for a failed one
        step_prefix = f"[Batch {i+1}/{total}] "
        base_prog = i / total
        chunk_prog = 1 / total
        saved_paths = []

        folder_parts = [p for p in [character_name.strip(), f"{batch_prefix_input.strip()}{start_number + i}" if batch_prefix_input.strip() else ""] if p]
        current_save_folder = os.path.join(*folder_parts) if folder_parts else ""

        for preview_base, preview_det, status, paths in run_comfy_generation(
            prompt, server_address, workflow_file, prompt_node_id,
            embedding_string, lora_string, lora_triggers,
            current_ksampler_seed, current_face_seed,
            resize_image=resize_checkbox, save_mode=save_mode_radio,
            save_folder=current_save_folder, custom_filename=custom_filename_input,
            progress_obj=progress, step_prefix=step_prefix,
            base_prog=base_prog, chunk_prog=chunk_prog / versions
        ):
            if preview_base is not None:
                last_base = preview_base
            if preview_det is not None:
                last_det = preview_det
            if paths:
                saved_paths = paths

            yield (
                last_base, last_det, status,
                gr.skip(), gr.skip(),
                gr.skip(), gr.skip(), gr.skip(),
                gr.skip(), gr.skip(), gr.skip(), gr.skip()
            )

        if saved_paths:
            all_batch_saved_paths.extend(saved_paths)

        best_img = last_det if last_det else last_base
        if best_img:
            latest_results.append((best_img, prompt, title))
            new_entry = create_and_save_thumbnail(best_img, prompt, title=title, saved_paths=saved_paths)
            if new_entry:
                new_entry["batch_id"] = batch_id
                current_history.insert(0, new_entry)
                save_history(current_history)

        if best_img and str(status).startswith("Success"):
            finished.add(i)
            if versions > 1 and new_entry and saved_paths:
                # Record this prompt as done first, so resuming never repeats version 1.
                state.update(finished=sorted(finished), saved_paths=all_batch_saved_paths)
                write_json(BATCH_STATE_FILE, state)
                for extra_base, extra_det, extra_status in generate_extra_versions(
                    new_entry, prompt, title, f"Prompt {i + 1} of {total}", versions,
                    server_address, workflow_file, prompt_node_id,
                    embedding_string, lora_string, lora_triggers, resize_checkbox, save_mode_radio,
                    progress, step_prefix, base_prog, chunk_prog
                ):
                    yield (
                        extra_base, extra_det, extra_status,
                        gr.skip(), gr.skip(),
                        gr.skip(), gr.skip(), gr.skip(),
                        gr.skip(), gr.skip(), gr.skip(), gr.skip()
                    )

        yield (
            last_base, last_det, f"Finished {i+1} out of {total} prompts.",
            current_history, format_history_for_gallery(current_history),
            gr.update(visible=True), latest_results,
            [(item[0], "") for item in latest_results],
            current_ksampler_seed, current_face_seed, gr.skip(),
            all_batch_saved_paths
        )

        current_ksampler_seed = next_seed_for_control(current_ksampler_seed, ksampler_seed_control)
        current_face_seed = next_seed_for_control(current_face_seed, face_seed_control)

        if current_ksampler_seed == -1:
            current_ksampler_seed = random.randint(1, 1125899906842624)
        if current_face_seed == -1:
            current_face_seed = random.randint(1, 1125899906842624)

        state.update(finished=sorted(finished), saved_paths=all_batch_saved_paths)
        state["args"][10], state["args"][12] = current_ksampler_seed, current_face_seed
        write_json(BATCH_STATE_FILE, state)

        gc.collect()

        if i + 1 < total:
            progress(base_prog + chunk_prog, desc=f"Loading prompt {i+2} into ComfyUI...")
            yield (
                last_base, last_det, f"Starting prompt {i+2}...",
                gr.skip(), gr.skip(),
                gr.skip(), gr.skip(), gr.skip(),
                current_ksampler_seed, current_face_seed, gr.skip(),
                all_batch_saved_paths
            )

    final_ksampler_seed = -1 if ksampler_seed_control == "randomize" else current_ksampler_seed
    final_face_seed = -1 if face_seed_control == "randomize" else current_face_seed

    url_text = build_batch_url_list(
        parsed_items, batch_prefix_input, custom_filename_input,
        save_mode_radio, character_name, base_url, start_number
    )
    save_batch_url_list(url_text)

    failed = total - len(finished)
    if failed:
        summary = f"⚠️ {len(finished)} of {total} prompts generated, {failed} failed ({status}). Click 'Resume Batch' to retry them."
    else:
        summary = f"🎉 Batch complete! Generated all {total} prompts."
        if os.path.exists(BATCH_STATE_FILE):
            os.remove(BATCH_STATE_FILE)
    if versions > 1 and waiting_reviews():
        summary += " Open Overall History to compare the versions."

    progress(1.0, desc=summary)
    yield (
        last_base, last_det, summary,
        current_history, format_history_for_gallery(current_history),
        gr.update(visible=True), latest_results,
        [(item[0], "") for item in latest_results],
        final_ksampler_seed, final_face_seed, url_text,
        all_batch_saved_paths
    )


def waiting_reviews():
    """Batch versions still to be compared. Using or discarding a set deletes its folder."""
    return [r for r in read_json(REVIEW_FILE, []) if os.path.isdir(r.get("dir", ""))]


def store_review(review):
    others = [r for r in waiting_reviews() if r["dir"] != review["dir"]]
    write_json(REVIEW_FILE, others + [review])


def show_waiting_reviews():
    history = load_history()
    queue = [r for r in waiting_reviews() if locate_history_index(history, r) is not None]
    if not queue:
        return candidate_reset_updates() + ([], "No versions are waiting to be compared.")
    message = f"🎲 {len(queue)} prompt{'s' if len(queue) != 1 else ''} to compare. The review panel is under Overall History."
    return review_outputs(queue[0], history) + (queue[1:], message)


def show_reviews_after_batch(current):
    """After a batch, open the first waiting set unless something is already being reviewed."""
    if current or not waiting_reviews():
        return candidate_skip() + (gr.skip(), gr.skip())
    return show_waiting_reviews()


def generate_extra_versions(
    entry, prompt, title, label, versions, server_address, workflow_file, prompt_node_id,
    embedding_string, lora_string, lora_triggers, resize_checkbox, save_mode_radio,
    progress, step_prefix, base_prog, chunk_prog
):
    """Versions 2..N of one batch prompt, kept aside to compare with version 1.
    Yields (base image, detailed image, status)."""
    cand_dir = os.path.join(CANDIDATES_DIR, f"{int(time.time())}_{uuid.uuid4().hex[:6]}")
    os.makedirs(cand_dir, exist_ok=True)
    saved_paths = list(entry.get("saved_paths") or [])
    review = {
        "dir": cand_dir, "history_idx": None, "entry_thumb": entry.get("thumb_path"),
        "entry_paths": saved_paths, "prompt": prompt, "total": versions - 1, "items": [],
        "label": f"{label} {title}".strip(),
    }
    for k in range(1, versions):
        ks_seed, face_seed = resolve_seed(-1), resolve_seed(-1)
        paths = [os.path.join(cand_dir, f"cand_{k + 1:02d}_{n + 1}.png") for n in range(len(saved_paths) or 1)]
        base = det = None
        status = ""
        for preview_base, preview_det, status, _ in run_comfy_generation(
            prompt, server_address, workflow_file, prompt_node_id,
            embedding_string, lora_string, lora_triggers, ks_seed, face_seed,
            resize_image=resize_checkbox, save_mode=save_mode_radio, progress_obj=progress,
            step_prefix=f"{step_prefix}version {k + 1}/{versions}: ",
            base_prog=base_prog + chunk_prog * k / versions, chunk_prog=chunk_prog / versions,
            direct_filepaths=paths
        ):
            base = preview_base if preview_base is not None else base
            det = preview_det if preview_det is not None else det
            yield base, det, status
        if str(status).startswith("Success") and any(os.path.exists(p) for p in paths):
            best = det or base
            review["items"].append({
                "index": k + 1, "paths": paths, "thumb": save_candidate_thumbnail(best, cand_dir, k + 1),
                "ks_seed": ks_seed, "face_seed": face_seed, "meta": best.info.get("cupb_meta"),
            })
            store_review(review)  # saved at once, so Stop keeps what is finished
        elif str(status).startswith("Error"):
            break
    if not review["items"]:
        discard_candidate_batch(review)


def resume_batch(history_list, progress=gr.Progress()):
    """Continue the last batch that didn't finish, with the settings it was started with."""
    state = read_json(BATCH_STATE_FILE, None)
    if not state:
        yield (None, None, "Nothing to resume: the last batch finished.", gr.skip(), gr.skip(),
               gr.skip(), gr.skip(), gr.skip(), gr.skip(), gr.skip(), gr.skip(), gr.skip())
        return
    yield from generate_batch("", *state["args"], history_list, progress=progress, resume=state)


# --- RE-RUN & REVERT LOGIC ---
def rerun_replace_core(
    selected_idx, history_list, override_prompt,
    server_address, workflow_file, prompt_node_id,
    embedding_string, lora_string, lora_triggers,
    resize_checkbox, save_mode_radio,
    extra_lora="", extra_lora_triggers="",
    progress=gr.Progress()
):
    print("\n[DEBUG RERUN CORE] Invoked rerun action")
    print(f"[DEBUG RERUN CORE] Selected index: {selected_idx}")
    print(f"[DEBUG RERUN CORE] Base LoRA list from settings: '{lora_string}'")
    print(f"[DEBUG RERUN CORE] Extra LoRA input from box: '{extra_lora}'")
    print(f"[DEBUG RERUN CORE] Base triggers: '{lora_triggers}'")
    print(f"[DEBUG RERUN CORE] Extra triggers from box: '{extra_lora_triggers}'")

    if selected_idx is None or selected_idx >= len(history_list):
        msg = "⚠️ Please select an image from the History first."
        print(f"[DEBUG WARNING] {msg}")
        yield None, None, msg, gr.skip(), gr.skip(), gr.skip(), gr.skip(), gr.skip(), gr.skip(), gr.skip()
        return

    entry = history_list[selected_idx]
    prompt_to_use = override_prompt.strip() if override_prompt and override_prompt.strip() else entry.get("prompt", "")
    title = entry.get("title", "")
    saved_paths = entry.get("saved_paths", [])

    final_lora_string, final_lora_triggers = combine_lora_args(
        lora_string, lora_triggers, extra_lora, extra_lora_triggers
    )

    print(f"[DEBUG RERUN CORE] Combined LoRAs to send: '{final_lora_string}'")
    print(f"[DEBUG RERUN CORE] Combined triggers to send: '{final_lora_triggers}'")

    for path in saved_paths:
        if os.path.exists(path):
            base_dir, full_name = os.path.split(path)
            name, ext = os.path.splitext(full_name)
            if not name.endswith("_old"):
                old_path = os.path.join(base_dir, f"{name}_old{ext}")
                if os.path.exists(old_path):
                    try:
                        os.remove(old_path)
                    except Exception:
                        pass
                try:
                    os.rename(path, old_path)
                    print(f"[DEBUG BACKUP] Preserved previous version as: {old_path}")
                except Exception as e:
                    print(f"[DEBUG ERROR] Could not rename file to _old: {e}")

    new_ksampler_seed = random.randint(1, 1125899906842624)
    new_face_seed = random.randint(1, 1125899906842624)

    last_base = None
    last_det = None
    new_saved_paths = []

    for preview_base, preview_det, status, paths in run_comfy_generation(
        prompt_to_use, server_address, workflow_file, prompt_node_id,
        embedding_string, final_lora_string, final_lora_triggers,
        new_ksampler_seed, new_face_seed,
        resize_image=resize_checkbox, save_mode=save_mode_radio,
        progress_obj=progress, direct_filepaths=saved_paths
    ):
        if preview_base is not None:
            last_base = preview_base
        if preview_det is not None:
            last_det = preview_det
        if paths:
            new_saved_paths = paths
        yield last_base, last_det, status, gr.skip(), gr.skip(), gr.skip(), gr.skip(), gr.skip(), gr.skip(), gr.skip()

    current_history = list(history_list)
    best_img = last_det if last_det else last_base
    updated_entry = None
    if best_img:
        old_thumb = entry.get("thumb_path")
        if old_thumb and os.path.exists(old_thumb):
            try:
                os.remove(old_thumb)
            except Exception:
                pass

        updated_entry = create_and_save_thumbnail(best_img, prompt_to_use, title=title, saved_paths=new_saved_paths or saved_paths)
        if updated_entry:
            current_history[selected_idx] = keep_group(updated_entry, entry)
            save_history(current_history)

    new_full_path = (new_saved_paths or saved_paths)[-1] if (new_saved_paths or saved_paths) else None
    if not new_full_path or not os.path.exists(new_full_path):
        new_full_path = updated_entry.get("thumb_path") if updated_entry else None
    new_file_badge = f"📁 {new_full_path}" if new_full_path else "No path recorded."

    yield (
        last_base, last_det,
        "✅ Image regenerated! Previous version preserved as '_old'.",
        current_history,
        gr.update(value=format_history_for_gallery(current_history), selected_index=None),
        selected_idx,
        title,
        prompt_to_use,
        view_path(new_full_path),
        new_file_badge
    )


# --- MULTI-CANDIDATE RE-RUN SYSTEM ---
# Candidate UI outputs, in order:
#   candidates_state, cand_gallery, cand_panel, cand_status,
#   cand_existing_image, cand_preview_image, cand_selected_idx, cand_pick_info
CANDIDATE_UI_OUTPUT_COUNT = 8
CANDIDATE_PICK_HINT = "👈 Click a candidate thumbnail to compare it with your current image."


def candidate_skip():
    return tuple(gr.skip() for _ in range(CANDIDATE_UI_OUTPUT_COUNT))


def candidate_reset_updates():
    return (None, [], gr.update(visible=False), "", None, None, None, CANDIDATE_PICK_HINT)


LORA_ROWS = 6
GRID_DIR = os.path.join(HISTORY_DIR, "grids")
MAX_GRID_CELLS = 25
GRID_AXES = ["(none)", "LoRA strength", "CFG", "Steps", "Sampler", "Seed"]


def parse_loras(lora_string):
    """'name:0.8, other' -> [('name', 0.8), ('other', 1.0)]."""
    loras = []
    for item in [x.strip() for x in (lora_string or "").split(",") if x.strip()]:
        match = re.fullmatch(r"(.*?)(?:\s*:\s*(-?\d*\.?\d+))?", item)
        name = re.sub(r"\.(safetensors|pt|ckpt)$", "", match.group(1).strip(), flags=re.IGNORECASE)
        if name:
            loras.append((name, float(match.group(2)) if match.group(2) else 1.0))
    return loras


def format_loras(loras):
    return ", ".join(name if strength == 1 else f"{name}:{round(strength, 2):g}" for name, strength in loras)


def fetch_loras(server_address):
    """Ask ComfyUI which LoRA files it has."""
    with urllib.request.urlopen(f"http://{server_address}/object_info/LoraLoader", timeout=5) as response:
        spec = json.loads(response.read())["LoraLoader"]["input"]["required"]["lora_name"]
    names = spec[0] if isinstance(spec[0], list) else spec[1]["options"]
    return [re.sub(r"\.(safetensors|pt|ckpt)$", "", n, flags=re.IGNORECASE) for n in names]


def refresh_lora_choices(server_address):
    try:
        names = fetch_loras(server_address)
    except Exception as e:
        note = f"⚠️ Could not get the LoRA list from ComfyUI ({e}). Start ComfyUI and click Refresh."
        return tuple(gr.skip() for _ in range(LORA_ROWS + 2)) + (note,)
    update = gr.update(choices=names)
    return (update,) * (LORA_ROWS + 2) + (f"{len(names)} LoRAs found.",)


def rows_from_loras(lora_string):
    loras = parse_loras(lora_string)[:LORA_ROWS]
    loras += [(None, 1.0)] * (LORA_ROWS - len(loras))
    return [gr.update(value=name) for name, _ in loras] + [gr.update(value=strength) for _, strength in loras]


def loras_from_rows(lora_string, *values):
    names, strengths = values[:LORA_ROWS], values[LORA_ROWS:]
    chosen = [(n, float(w)) for n, w in zip(names, strengths) if n]
    return format_loras(chosen + parse_loras(lora_string)[LORA_ROWS:])  # keep extras typed by hand


# --- COMPARISON GRID ---
def parse_axis(kind, text, lora_name):
    """[(label, value)] for one grid axis. Raises ValueError with a message for the user."""
    if kind == "(none)":
        return [("", None)]
    values = [v.strip() for v in (text or "").split(",") if v.strip()]
    if not values:
        raise ValueError(f"Enter values for {kind}, separated by commas.")
    if kind == "LoRA strength" and not (lora_name or "").strip():
        raise ValueError("Choose which LoRA the strength applies to.")
    try:
        if kind in ("LoRA strength", "CFG"):
            values = [float(v) for v in values]
        elif kind in ("Steps", "Seed"):
            values = [int(v) for v in values]
    except ValueError:
        raise ValueError(f"{kind} needs numbers, separated by commas.")
    prefix = lora_name.strip() if kind == "LoRA strength" else kind
    return [(f"{prefix} {v}", v) for v in values]


def apply_axis(kind, value, lora_name, cell):
    if kind == "LoRA strength":
        name = parse_loras(lora_name)[0][0]
        loras = dict(cell["loras"])
        loras[name] = value
        cell["loras"] = list(loras.items())
    elif kind == "Seed":
        cell["seed"] = value
    elif kind != "(none)":
        field = {"CFG": "cfg", "Steps": "steps", "Sampler": "sampler_name"}[kind]
        cell["overrides"][("98", field)] = value


def draw_grid(cells, x_labels, y_labels):
    """cells: {(row, column): image}. Returns one labelled picture."""
    width, height = next(iter(cells.values())).size
    scale = min(1.0, 512 / max(width, height))
    width, height = max(1, int(width * scale)), max(1, int(height * scale))
    try:
        font = ImageFont.load_default(size=18)
    except TypeError:
        font = ImageFont.load_default()
    left = 220 if any(y_labels) else 0
    top = 34 if any(x_labels) else 0
    sheet = Image.new("RGB", (left + (width + 6) * len(x_labels), top + (height + 6) * len(y_labels)), "white")
    draw = ImageDraw.Draw(sheet)
    for column, label in enumerate(x_labels):
        draw.text((left + column * (width + 6) + 8, 6), label, fill="black", font=font)
    for row, label in enumerate(y_labels):
        draw.text((8, top + row * (height + 6) + 8), label, fill="black", font=font)
    for (row, column), image in cells.items():
        sheet.paste(image.convert("RGB").resize((width, height), Image.LANCZOS),
                    (left + column * (width + 6), top + row * (height + 6)))
    return sheet


def run_grid(
    prompt, x_kind, x_values, x_lora, y_kind, y_values, y_lora, seed,
    server_address, workflow_file, prompt_node_id, embedding_string, lora_string, lora_triggers,
    progress=gr.Progress()
):
    def out(status, picture=gr.skip(), path=gr.skip()):
        return picture, path, status

    if not (prompt or "").strip():
        yield out("⚠️ Enter a prompt for the grid.")
        return
    try:
        xs = parse_axis(x_kind, x_values, x_lora)
        ys = parse_axis(y_kind, y_values, y_lora)
    except ValueError as e:
        yield out(f"⚠️ {e}")
        return
    total = len(xs) * len(ys)
    if total > MAX_GRID_CELLS:
        yield out(f"⚠️ That is {total} images. The limit is {MAX_GRID_CELLS}.")
        return

    base_seed, face_seed = resolve_seed(seed), resolve_seed(-1)
    final_loras, final_triggers = combine_lora_args(lora_string, lora_triggers)
    os.makedirs(GRID_DIR, exist_ok=True)
    grid_path = os.path.join(GRID_DIR, f"grid_{datetime.now():%Y%m%d_%H%M%S}.png")
    yield out(f"Making {total} images with seed {base_seed}...", None, None)

    cells, number = {}, 0
    for row, (_, y_value) in enumerate(ys):
        for column, (_, x_value) in enumerate(xs):
            cell = {"loras": parse_loras(final_loras), "seed": base_seed, "overrides": {}}
            apply_axis(x_kind, x_value, x_lora, cell)
            apply_axis(y_kind, y_value, y_lora, cell)
            base = detailed = None
            status = ""
            # save_mode "None" keeps grid images out of the output folders and history.
            for preview_base, preview_det, status, _ in run_comfy_generation(
                prompt, server_address, workflow_file, prompt_node_id,
                embedding_string, format_loras(cell["loras"]), final_triggers,
                cell["seed"], face_seed, resize_image=True, save_mode="None",
                progress_obj=progress, step_prefix=f"[Grid {number + 1}/{total}] ",
                base_prog=number / total, chunk_prog=1 / total, node_overrides=cell["overrides"]
            ):
                base = preview_base if preview_base is not None else base
                detailed = preview_det if preview_det is not None else detailed
                yield out(status)
            number += 1
            if not str(status).startswith("Success"):
                yield out(f"⚠️ Stopped at image {number} of {total}: {status}")
                return
            cells[(row, column)] = detailed or base
            sheet = draw_grid(cells, [x[0] for x in xs], [y[0] for y in ys])
            sheet.save(grid_path)
            yield out(f"{number} of {total} done.", sheet, grid_path)
    yield out(f"✅ Grid finished ({total} images, seed {base_seed}). Saved as {grid_path}")


def combine_lora_args(lora_string, lora_triggers, extra_lora="", extra_lora_triggers=""):
    # One entry per LoRA; an extra LoRA with the same name overrides the strength.
    final_lora_string = format_loras(list(dict(parse_loras(lora_string) + parse_loras(extra_lora)).items()))

    combined_triggers = [t.strip() for t in [lora_triggers, extra_lora_triggers] if t and t.strip()]
    final_lora_triggers = ", ".join(combined_triggers)
    return final_lora_string, final_lora_triggers


def resolve_entry_image_path(entry):
    full_path = entry.get("full_image_path")
    if not full_path and entry.get("saved_paths"):
        full_path = entry["saved_paths"][-1]
    if not full_path or not os.path.exists(full_path):
        full_path = entry.get("thumb_path")
    return view_path(full_path)


def resolve_entry_real_path(entry):
    """Like resolve_entry_image_path but the real on-disk path (not the cache-busted display copy)."""
    full_path = entry.get("full_image_path")
    if not full_path and entry.get("saved_paths"):
        full_path = entry["saved_paths"][-1]
    if not full_path or not os.path.exists(full_path):
        full_path = entry.get("thumb_path")
    return full_path


def save_candidate_thumbnail(img, cand_dir, index):
    thumb = img.copy()
    thumb.thumbnail((416, 608), Image.LANCZOS)
    if thumb.mode in ("RGBA", "P"):
        thumb = thumb.convert("RGB")
    thumb_path = os.path.join(cand_dir, f"thumb_{index:02d}.jpg")
    thumb.save(thumb_path, format="JPEG", quality=88)
    return thumb_path


def candidate_gallery_value(batch):
    return [(it["thumb"], f"#{it['index']}") for it in batch["items"]]


def candidate_status_md(done, total, finished=False, failed=0):
    if finished and failed == 0:
        head = f"**✅ All {done} candidate{'s' if done != 1 else ''} ready.**"
    elif finished:
        head = f"**✅ {done} of {total} candidates ready** ({failed} failed)."
    else:
        head = f"**{done} of {total} candidates ready.**"
    return (
        f"{head} Click a thumbnail to compare it with your current image, then choose "
        "**Use Selected** — or **Keep Existing** to discard them all."
    )


def discard_candidate_batch(batch):
    """Delete a candidate batch's temp folder (only ever inside CANDIDATES_DIR)."""
    if not batch or not batch.get("dir"):
        return
    try:
        target = os.path.abspath(batch["dir"])
        root = os.path.abspath(CANDIDATES_DIR)
        if target.startswith(root + os.sep) and os.path.isdir(target):
            shutil.rmtree(target, ignore_errors=True)
            print(f"[DEBUG CANDIDATES] Removed candidate folder: {target}")
    except Exception as e:
        print(f"[DEBUG ERROR] Could not clean candidate folder: {e}")


def locate_history_index(history_list, batch):
    """Find the history entry a candidate batch belongs to, even if the list has shifted."""
    paths = batch.get("entry_paths") or []
    thumb = batch.get("entry_thumb")
    idx = batch.get("history_idx")

    def matches(e):
        return bool((paths and e.get("saved_paths") == paths) or (thumb and e.get("thumb_path") == thumb))

    if idx is not None and 0 <= idx < len(history_list) and matches(history_list[idx]):
        return idx
    for i, e in enumerate(history_list):
        if matches(e):
            return i
    return None


def backup_existing_file(path):
    """Rename an existing file to *_old (replacing any older backup), like the classic re-run does."""
    if not os.path.exists(path):
        return
    base_dir, full_name = os.path.split(path)
    name, ext = os.path.splitext(full_name)
    if name.endswith("_old"):
        return
    old_path = os.path.join(base_dir, f"{name}_old{ext}")
    if os.path.exists(old_path):
        try:
            os.remove(old_path)
        except Exception:
            pass
    try:
        os.rename(path, old_path)
        print(f"[DEBUG BACKUP] Preserved previous version as: {old_path}")
    except Exception as e:
        print(f"[DEBUG ERROR] Could not rename file to _old: {e}")


def rerun_candidates_core(
    selected_idx, history_list, override_prompt, count,
    server_address, workflow_file, prompt_node_id,
    embedding_string, lora_string, lora_triggers,
    resize_checkbox, save_mode_radio,
    extra_lora="", extra_lora_triggers="", old_candidates=None,
    progress=gr.Progress()
):
    print(f"\n[DEBUG CANDIDATES] Generating {count} candidates for history index {selected_idx}")
    hist_skip = tuple(gr.skip() for _ in range(7))

    if selected_idx is None or selected_idx >= len(history_list):
        msg = "⚠️ Please select an image from the History first."
        yield (None, None, msg) + hist_skip + candidate_skip()
        return

    entry = history_list[selected_idx]
    prompt_to_use = override_prompt.strip() if override_prompt and override_prompt.strip() else entry.get("prompt", "")
    saved_paths = list(entry.get("saved_paths", []))
    final_lora_string, final_lora_triggers = combine_lora_args(
        lora_string, lora_triggers, extra_lora, extra_lora_triggers
    )

    # A new run replaces any batch that was still waiting for a decision.
    discard_candidate_batch(old_candidates)

    n_paths = len(saved_paths) if saved_paths else (2 if save_mode_radio == "Save Both" else 1)
    cand_dir = os.path.join(CANDIDATES_DIR, f"{int(time.time())}_{uuid.uuid4().hex[:6]}")
    os.makedirs(cand_dir, exist_ok=True)

    batch = {
        "dir": cand_dir,
        "history_idx": selected_idx,
        "entry_thumb": entry.get("thumb_path"),
        "entry_paths": saved_paths,
        "prompt": prompt_to_use,
        "total": count,
        "items": [],
    }

    def snapshot():
        return dict(batch, items=list(batch["items"]))

    yield (
        (None, None, f"Starting {count} candidates...") + hist_skip +
        (snapshot(), [], gr.update(visible=True), candidate_status_md(0, count),
         resolve_entry_image_path(entry), None, None, CANDIDATE_PICK_HINT)
    )

    failed = 0
    last_status = ""
    for k in range(count):
        ks_seed = random.randint(1, 1125899906842624)
        face_seed = random.randint(1, 1125899906842624)
        cand_paths = [os.path.join(cand_dir, f"cand_{k + 1:02d}_{i + 1}.png") for i in range(n_paths)]
        cand_base = None
        cand_det = None
        cand_saved = []
        prefix = f"[Candidate {k + 1}/{count}] "

        for preview_base, preview_det, status, paths in run_comfy_generation(
            prompt_to_use, server_address, workflow_file, prompt_node_id,
            embedding_string, final_lora_string, final_lora_triggers,
            ks_seed, face_seed,
            resize_image=resize_checkbox, save_mode=save_mode_radio,
            step_prefix=prefix, base_prog=k / count, chunk_prog=1.0 / count,
            progress_obj=progress, direct_filepaths=cand_paths
        ):
            last_status = status
            if preview_base is not None:
                cand_base = preview_base
            if preview_det is not None:
                cand_det = preview_det
            if paths:
                cand_saved = paths
            yield (cand_base, cand_det, status) + hist_skip + candidate_skip()

        best_img = cand_det if cand_det else cand_base
        if best_img and any(os.path.exists(p) for p in cand_paths):
            thumb_path = save_candidate_thumbnail(best_img, cand_dir, k + 1)
            batch["items"].append({
                "index": k + 1,
                "paths": cand_paths,
                "thumb": thumb_path,
                "ks_seed": ks_seed,
                "face_seed": face_seed,
                "meta": best_img.info.get("cupb_meta"),
            })
            yield (
                (cand_base, cand_det, f"{prefix}Done — {len(batch['items'])} of {count} ready.") + hist_skip +
                (snapshot(), candidate_gallery_value(batch), gr.skip(),
                 candidate_status_md(len(batch["items"]), count),
                 gr.skip(), gr.skip(), gr.skip(), gr.skip())
            )
        else:
            failed += 1
            print(f"[DEBUG CANDIDATES] Candidate {k + 1} produced no image ({last_status})")
            if str(last_status).startswith("Error"):
                break  # server/workflow problem: don't burn through the remaining candidates

    done = len(batch["items"])
    if done == 0:
        discard_candidate_batch(batch)
        yield (
            (None, None, f"⚠️ No candidates were produced. {last_status}") + hist_skip +
            candidate_reset_updates()
        )
        return

    gc.collect()
    yield (
        (None, None, f"🎲 {done} candidate{'s' if done != 1 else ''} ready — pick the best one below, or keep your existing image.") +
        hist_skip +
        (snapshot(), candidate_gallery_value(batch), gr.update(visible=True),
         candidate_status_md(done, count, finished=True, failed=count - done),
         gr.skip(), gr.skip(), gr.skip(), gr.skip())
    )


def on_candidate_selected(evt: gr.SelectData, batch):
    if not batch or evt.index is None or evt.index >= len(batch["items"]):
        return gr.skip(), None, "⚠️ Candidate not found."
    item = batch["items"][evt.index]
    existing = [p for p in item["paths"] if os.path.exists(p)]
    if not existing:
        return None, None, "⚠️ This candidate's file is missing."
    if batch.get("mode") == "inpaint":
        info = (
            f"**Inpaint candidate #{item['index']}** of {batch['total']} · "
            f"seed `{item['ks_seed']}`"
        )
    else:
        info = (
            f"**Candidate #{item['index']}** of {batch['total']} · "
            f"KSampler seed `{item['ks_seed']}` · FaceDetailer seed `{item['face_seed']}`"
        )
    return existing[-1], evt.index, info


def apply_selected_candidate(cand_idx, batch, history_list):
    def warn(msg):
        return (gr.skip(), gr.skip(), msg) + tuple(gr.skip() for _ in range(7)) + candidate_skip()

    if not batch or not batch.get("items"):
        return warn("⚠️ No candidates to apply.")
    if cand_idx is None or cand_idx >= len(batch["items"]):
        return warn("⚠️ Click a candidate thumbnail first — or choose “Keep Existing”.")

    item = batch["items"][cand_idx]
    current_history = list(history_list)
    idx = locate_history_index(current_history, batch)
    if idx is None:
        return warn("⚠️ The original history entry changed since these candidates were made. Choose “Keep Existing” and re-run.")

    entry = current_history[idx]
    saved_paths = list(entry.get("saved_paths", []))

    pairs = []  # (candidate file, destination)
    if batch.get("target_last_only") and saved_paths:
        # Inpaint candidates only replace the final (last-saved) image.
        cand_file = item["paths"][-1]
        if os.path.exists(cand_file):
            pairs.append((cand_file, saved_paths[-1]))
        final_paths = saved_paths
    elif saved_paths:
        for cand_file, target in zip(item["paths"], saved_paths):
            if os.path.exists(cand_file):
                pairs.append((cand_file, target))
        final_paths = saved_paths
    else:
        final_paths = []
        for i, cand_file in enumerate(item["paths"]):
            if os.path.exists(cand_file):
                target = f"upscaled_cand_{uuid.uuid4().hex[:8]}_{i + 1}.png"
                pairs.append((cand_file, target))
                final_paths.append(target)

    if not pairs:
        return warn("⚠️ This candidate's image file is missing.")

    for cand_file, target in pairs:
        backup_existing_file(target)
        os.makedirs(os.path.dirname(target) or ".", exist_ok=True)
        shutil.move(cand_file, target)
        print(f"[DEBUG CANDIDATES] Applied {cand_file} -> {target}")

    new_full_path = final_paths[-1]
    chosen_img = None
    try:
        chosen_img = Image.open(new_full_path)
        chosen_img.load()
    except Exception as e:
        print(f"[DEBUG ERROR] Could not open applied image: {e}")

    if chosen_img:
        chosen_img.info["cupb_meta"] = item.get("meta")
        old_thumb = entry.get("thumb_path")
        if old_thumb and os.path.exists(old_thumb):
            try:
                os.remove(old_thumb)
            except Exception:
                pass
        updated_entry = create_and_save_thumbnail(
            chosen_img, batch["prompt"], title=entry.get("title", ""), saved_paths=final_paths
        )
        if updated_entry:
            current_history[idx] = keep_group(updated_entry, entry)
            if batch.get("mode") == "inpaint" and entry.get("meta"):
                updated_entry["meta"] = dict(entry["meta"], inpainted=True)
            save_history(current_history)

    discarded = len(batch["items"]) - 1
    discard_candidate_batch(batch)

    return (
        None, chosen_img,
        f"✅ Candidate #{item['index']} applied. Previous version preserved as '_old' ({discarded} other candidate{'s' if discarded != 1 else ''} discarded).",
        current_history,
        gr.update(value=format_history_for_gallery(current_history), selected_index=None),
        idx,
        entry.get("title", ""),
        batch["prompt"],
        view_path(new_full_path),
        f"📁 {new_full_path}",
    ) + candidate_reset_updates()


def keep_existing_discard_candidates(batch):
    count = len(batch["items"]) if batch and batch.get("items") else 0
    discard_candidate_batch(batch)
    return (
        f"🛡️ Kept your existing image — {count} candidate{'s' if count != 1 else ''} discarded.",
    ) + candidate_reset_updates()


def rerun_generation_core(
    selected_idx, history_list, override_prompt,
    server_address, workflow_file, prompt_node_id,
    embedding_string, lora_string, lora_triggers,
    resize_checkbox, save_mode_radio,
    extra_lora="", extra_lora_triggers="",
    num_candidates=1, old_candidates=None,
    progress=gr.Progress()
):
    try:
        count = int(num_candidates or 1)
    except (TypeError, ValueError):
        count = 1
    count = max(1, min(MAX_CANDIDATES, count))

    if count <= 1:
        # Classic behaviour: regenerate and replace immediately (previous version kept as _old).
        for out in rerun_replace_core(
            selected_idx, history_list, override_prompt,
            server_address, workflow_file, prompt_node_id,
            embedding_string, lora_string, lora_triggers,
            resize_checkbox, save_mode_radio,
            extra_lora=extra_lora, extra_lora_triggers=extra_lora_triggers,
            progress=progress
        ):
            yield tuple(out) + candidate_skip()
    else:
        yield from rerun_candidates_core(
            selected_idx, history_list, override_prompt, count,
            server_address, workflow_file, prompt_node_id,
            embedding_string, lora_string, lora_triggers,
            resize_checkbox, save_mode_radio,
            extra_lora=extra_lora, extra_lora_triggers=extra_lora_triggers,
            old_candidates=old_candidates, progress=progress
        )


def rerun_generation_same_prompt(
    selected_idx, history_list,
    server_address, workflow_file, prompt_node_id,
    embedding_string, lora_string, lora_triggers,
    resize_checkbox, save_mode_radio,
    num_candidates=1, old_candidates=None,
    progress=gr.Progress()
):
    yield from rerun_generation_core(
        selected_idx, history_list, None,
        server_address, workflow_file, prompt_node_id,
        embedding_string, lora_string, lora_triggers,
        resize_checkbox, save_mode_radio,
        num_candidates=num_candidates, old_candidates=old_candidates,
        progress=progress
    )


def rerun_generation_different_prompt(
    selected_idx, history_list, custom_prompt,
    server_address, workflow_file, prompt_node_id,
    embedding_string, lora_string, lora_triggers,
    resize_checkbox, save_mode_radio,
    num_candidates=1, old_candidates=None,
    progress=gr.Progress()
):
    yield from rerun_generation_core(
        selected_idx, history_list, custom_prompt,
        server_address, workflow_file, prompt_node_id,
        embedding_string, lora_string, lora_triggers,
        resize_checkbox, save_mode_radio,
        num_candidates=num_candidates, old_candidates=old_candidates,
        progress=progress
    )


def rerun_generation_with_extra_lora(
    selected_idx, history_list, custom_prompt,
    extra_lora, extra_lora_triggers,
    server_address, workflow_file, prompt_node_id,
    embedding_string, lora_string, lora_triggers,
    resize_checkbox, save_mode_radio,
    num_candidates=1, old_candidates=None,
    progress=gr.Progress()
):
    print("\n[DEBUG CLICK] '✨ Re-run (+ Extra LoRA)' button clicked!")
    yield from rerun_generation_core(
        selected_idx, history_list, custom_prompt,
        server_address, workflow_file, prompt_node_id,
        embedding_string, lora_string, lora_triggers,
        resize_checkbox, save_mode_radio,
        extra_lora=extra_lora, extra_lora_triggers=extra_lora_triggers,
        num_candidates=num_candidates, old_candidates=old_candidates,
        progress=progress
    )


def revert_previous_image(selected_idx, history_list):
    if selected_idx is None or selected_idx >= len(history_list):
        return None, None, "⚠️ Please select an image from History to revert.", gr.skip(), gr.skip(), gr.skip(), gr.skip(), gr.skip()

    entry = history_list[selected_idx]
    saved_paths = entry.get("saved_paths", [])

    reverted_any = False
    reverted_img = None

    for path in saved_paths:
        base_dir, full_name = os.path.split(path)
        name, ext = os.path.splitext(full_name)
        old_path = os.path.join(base_dir, f"{name}_old{ext}")

        if os.path.exists(old_path):
            temp_path = os.path.join(base_dir, f"{name}_temp{ext}")
            if os.path.exists(path):
                os.rename(path, temp_path)
            os.rename(old_path, path)
            if os.path.exists(temp_path):
                os.rename(temp_path, old_path)

            reverted_any = True
            try:
                reverted_img = Image.open(path)
            except Exception:
                pass

    if not reverted_any:
        return None, None, "⚠️ No '_old' version found to revert for this generation.", gr.skip(), gr.skip(), gr.skip(), gr.skip(), gr.skip()

    current_history = list(history_list)
    reverted_path = None
    if reverted_img:
        old_thumb = entry.get("thumb_path")
        if old_thumb and os.path.exists(old_thumb):
            try:
                os.remove(old_thumb)
            except Exception:
                pass

        new_thumb = create_and_save_thumbnail(reverted_img, entry.get("prompt", ""), entry.get("title", ""), saved_paths)
        current_history[selected_idx] = keep_group(new_thumb, entry)
        # The two versions swap places, so their settings do too.
        new_thumb["meta"], new_thumb["prev_meta"] = entry.get("prev_meta"), entry.get("meta")
        save_history(current_history)
        reverted_path = saved_paths[-1] if saved_paths else new_thumb.get("thumb_path")

    file_badge = f"📁 {reverted_path}" if reverted_path else "No path recorded."

    return (
        None, reverted_img,
        "↩️ Restored original image from '_old' version successfully.",
        current_history,
        gr.update(value=format_history_for_gallery(current_history), selected_index=None),
        selected_idx, view_path(reverted_path), file_badge
    )


# --- REGION INPAINT SYSTEM ---
# Paint over part of an image, crop around it, re-generate just that crop in ComfyUI
# (SetLatentNoiseMask inpainting), then feather the result back into the full image.
# Results go through the same candidate review panel as multi-candidate re-runs.
INPAINT_TARGET_AREA = 1024 * 1024   # the crop is scaled up toward this pixel count
INPAINT_MAX_SCALE = 4.0


def extract_painted_mask(editor_value):
    """Return an 'L' mask (255 = painted) from a Gradio sketch-tool value, or None."""
    if not isinstance(editor_value, dict):
        return None
    mask = editor_value.get("mask")
    if mask is None:
        return None
    if not isinstance(mask, Image.Image):
        try:
            mask = Image.fromarray(np.asarray(mask))
        except Exception:
            return None
    arr = np.array(mask.convert("RGBA"))
    alpha = arr[..., 3]
    if alpha.min() < 255:
        painted = alpha > 20              # strokes live in the alpha channel
    else:
        painted = arr[..., :3].max(axis=2) > 20   # opaque mask: strokes are the bright pixels
    return Image.fromarray(painted.astype("uint8") * 255)


def grow_mask(mask, px):
    if px <= 0:
        return mask
    blurred = mask.filter(ImageFilter.GaussianBlur(px / 2.0))
    return blurred.point(lambda v: 255 if v > 10 else 0)


def fill_from_surroundings(img, mask):
    """Replace the masked pixels with a smooth fill taken from around them, so the sampler
    doesn't see the object that has to be removed."""
    rgb = np.asarray(img.convert("RGB"), dtype=np.float32)
    hole = np.asarray(mask.convert("L")) > 10
    if not hole.any() or hole.all():
        return img
    values, known = rgb * (~hole)[..., None], (~hole).astype(np.float32)
    levels = [(values, known)]
    # Shrink until every hole has been averaged with known pixels.
    while max(known.shape) > 1:
        h, w = known.shape
        pad = ((0, h % 2), (0, w % 2))
        v = np.pad(values, pad + ((0, 0),))
        k = np.pad(known, pad)
        values = v[0::2, 0::2] + v[1::2, 0::2] + v[0::2, 1::2] + v[1::2, 1::2]
        known = k[0::2, 0::2] + k[1::2, 0::2] + k[0::2, 1::2] + k[1::2, 1::2]
        levels.append((values, known))
    filled = values / np.maximum(known, 1e-6)[..., None]
    for values, known in reversed(levels[:-1]):
        h, w = known.shape
        coarse = Image.fromarray(np.clip(filled, 0, 255).astype("uint8"))
        coarse = coarse.resize((filled.shape[1] * 2, filled.shape[0] * 2), Image.BILINEAR)
        filled = np.asarray(coarse, dtype=np.float32)[:h, :w].copy()
        filled[known > 0] = values[known > 0] / known[known > 0][:, None]
    out = np.where(hole[..., None], filled, rgb)
    return Image.fromarray(np.clip(out, 0, 255).astype("uint8"))


def upload_image_to_comfy(pil_img, filename, server_address):
    """Upload an image to ComfyUI's input folder and return the name to use in LoadImage."""
    buf = io.BytesIO()
    pil_img.save(buf, format="PNG")
    boundary = uuid.uuid4().hex
    crlf = b"\r\n"
    body = b""
    for name, value in (("type", "input"), ("overwrite", "true")):
        body += f"--{boundary}".encode() + crlf
        body += f'Content-Disposition: form-data; name="{name}"'.encode() + crlf + crlf
        body += value.encode() + crlf
    body += f"--{boundary}".encode() + crlf
    body += f'Content-Disposition: form-data; name="image"; filename="{filename}"'.encode() + crlf
    body += b"Content-Type: image/png" + crlf + crlf
    body += buf.getvalue() + crlf
    body += f"--{boundary}--".encode() + crlf

    req = urllib.request.Request(
        f"http://{server_address}/upload/image", data=body,
        headers={"Content-Type": f"multipart/form-data; boundary={boundary}"}
    )
    with urllib.request.urlopen(req) as resp:
        result = json.loads(resp.read())
    name = result["name"]
    if result.get("subfolder"):
        name = f"{result['subfolder']}/{name}"
    return name


def build_inpaint_workflow(base_workflow, image_name, mask_name, positive_text, lora_files, seed, denoise, extra_negative=""):
    """Small core-nodes-only inpaint graph, reusing checkpoint/sampler settings from the main workflow."""
    ckpt_inputs = base_workflow["4"]["inputs"]
    clip_skip = base_workflow.get("19", {}).get("inputs", {}).get("stop_at_clip_layer", -2)
    neg_text = base_workflow.get("7", {}).get("inputs", {}).get("text", "worst quality, low quality")
    ks = base_workflow.get("98", {}).get("inputs", {})
    user_negative = str(CURRENT_SETTINGS.get("negative") or "").strip()
    extra_negative = ", ".join(x for x in (extra_negative, user_negative) if x)
    if extra_negative:
        neg_text = f"{extra_negative}, {neg_text if isinstance(neg_text, str) else 'worst quality, low quality'}"

    wf = {
        "ckpt": {"class_type": "CheckpointLoaderSimple", "inputs": {"ckpt_name": ckpt_inputs["ckpt_name"]}},
        "clipskip": {"class_type": "CLIPSetLastLayer",
                     "inputs": {"stop_at_clip_layer": clip_skip, "clip": ["ckpt", 1]}},
    }
    current_model = ["ckpt", 0]
    current_clip = ["clipskip", 0]
    for idx, (lora_file, strength) in enumerate(lora_files):
        node_id = f"inp_lora_{idx + 1}"
        wf[node_id] = {
            "class_type": "LoraLoader",
            "inputs": {"lora_name": lora_file, "strength_model": strength, "strength_clip": strength,
                       "model": current_model, "clip": current_clip}
        }
        current_model = [node_id, 0]
        current_clip = [node_id, 1]

    wf["pos"] = {"class_type": "CLIPTextEncode", "inputs": {"text": positive_text, "clip": current_clip}}
    wf["neg"] = {"class_type": "CLIPTextEncode", "inputs": {"text": neg_text, "clip": current_clip}}
    wf["img"] = {"class_type": "LoadImage", "inputs": {"image": image_name}}
    wf["mask"] = {"class_type": "LoadImageMask", "inputs": {"image": mask_name, "channel": "red"}}
    wf["enc"] = {"class_type": "VAEEncode", "inputs": {"pixels": ["img", 0], "vae": ["ckpt", 2]}}
    wf["noisemask"] = {"class_type": "SetLatentNoiseMask", "inputs": {"samples": ["enc", 0], "mask": ["mask", 0]}}
    wf["ks"] = {
        "class_type": "KSampler",
        "inputs": {
            "model": current_model, "seed": seed,
            "steps": ks.get("steps", 30), "cfg": ks.get("cfg", 5.5),
            "sampler_name": ks.get("sampler_name", "euler_ancestral"),
            "scheduler": ks.get("scheduler", "karras"),
            "positive": ["pos", 0], "negative": ["neg", 0],
            "latent_image": ["noisemask", 0], "denoise": denoise
        }
    }
    wf["dec"] = {"class_type": "VAEDecode", "inputs": {"samples": ["ks", 0], "vae": ["ckpt", 2]}}
    wf["out"] = {"class_type": "PreviewImage", "inputs": {"images": ["dec", 0]}}
    return wf


def run_inpaint_crop(
    base_workflow, image_name, mask_name, positive_text, lora_files, seed, denoise,
    server_address, step_prefix="", progress_obj=None, base_prog=0.0, chunk_prog=1.0, extra_negative=""
):
    """Generator yielding (preview_img, status_text, final_crop_or_None)."""
    def set_prog(fraction, text):
        if progress_obj is not None:
            progress_obj(base_prog + fraction * chunk_prog, desc=text)

    text = f"{step_prefix}Queueing inpaint..."
    set_prog(0.0, text)
    yield None, text, None

    ws = websocket.WebSocket()
    try:
        wf = build_inpaint_workflow(base_workflow, image_name, mask_name, positive_text, lora_files, seed, denoise, extra_negative)
        print(f"[DEBUG INPAINT] Positive prompt: {positive_text}")
        print(f"[DEBUG INPAINT] LoRAs: {lora_files} | denoise {denoise} | seed {seed}")
        ws.connect(f"ws://{server_address}/ws?clientId={client_id}")

        try:
            queue_res = queue_prompt(wf, server_address)
        except urllib.error.HTTPError as he:
            detail = he.read().decode("utf-8", errors="replace")[:600]
            raise RuntimeError(f"ComfyUI rejected the inpaint graph: {detail}")
        prompt_id = queue_res.get("prompt_id")

        last_preview = None
        last_fraction = 0.05
        last_text = f"{step_prefix}Queued, waiting..."
        set_prog(last_fraction, last_text)
        yield None, last_text, None

        while True:
            out = ws.recv()
            if isinstance(out, str):
                message = json.loads(out)
                msg_type = message.get("type")
                data = message.get("data", {})
                if msg_type == "progress":
                    last_fraction = 0.1 + 0.8 * (data["value"] / max(1, data["max"]))
                    last_text = f"{step_prefix}Sampling: Step {data['value']} of {data['max']}"
                    set_prog(last_fraction, last_text)
                    yield last_preview, last_text, None
                elif msg_type == "execution_error" and data.get("prompt_id") == prompt_id:
                    raise RuntimeError(data.get("exception_message", "execution error"))
                elif msg_type == "execution_interrupted" and data.get("prompt_id") == prompt_id:
                    raise RuntimeError("interrupted")
                elif msg_type == "executing":
                    if data.get("node") is None and data.get("prompt_id") == prompt_id:
                        break
            elif isinstance(out, bytes) and len(out) > 8:
                try:
                    last_preview = Image.open(io.BytesIO(out[8:]))
                    yield last_preview, last_text, None
                except Exception:
                    pass

        set_prog(0.95, f"{step_prefix}Downloading region...")
        history = get_history(prompt_id, server_address).get(prompt_id, {})
        node_output = history.get("outputs", {}).get("out", {})
        if not node_output.get("images"):
            raise RuntimeError("ComfyUI finished but returned no image.")
        info = node_output["images"][0]
        data = get_image(info["filename"], info["subfolder"], info["type"], server_address)
        result = Image.open(io.BytesIO(data)).convert("RGB")
        yield last_preview, f"{step_prefix}Region generated.", result
    except Exception as e:
        print(f"[DEBUG ERROR] Inpaint failed: {e}")
        import traceback
        traceback.print_exc()
        yield None, f"Error: {e}", None
    finally:
        try:
            ws.close()
        except Exception:
            pass


def show_in_editor(entry):
    """Clear the paint editor, then load the image. The editor only redraws when its value
    changes, so sending the same image again without clearing would leave it empty."""
    yield None
    time.sleep(0.2)
    yield resolve_entry_image_path(entry)


def load_editor_from_select(evt: gr.SelectData, history_list):
    if not history_list or evt.index is None or evt.index >= len(history_list):
        yield gr.skip()
        return
    yield from show_in_editor(history_list[evt.index])


def load_editor_from_state(selected_idx, history_list):
    if selected_idx is None or selected_idx >= len(history_list):
        yield gr.skip()
        return
    yield from show_in_editor(history_list[selected_idx])


INPAINT_MODES = ["Redo area", "Change something", "Add something", "Remove something"]
# mode: (denoise, object box label or None, object example, prompt label, prompt example)
INPAINT_MODE_UI = {
    "Redo area": (0.55, None, "", "Region prompt (optional)",
                  "e.g. detailed hands, five fingers — leave blank to use the prompt above"),
    "Change something": (0.8, "What are you changing? (optional)", "e.g. table",
                         "Change it into (required)", "e.g. wooden chair"),
    "Add something": (0.9, None, "", "What should be added? (required)", "e.g. a cup of coffee"),
    "Remove something": (0.85, "What are you removing? (optional, helps keep it away)", "e.g. chair",
                         "What should be there instead? (optional)", "e.g. wooden floor, plain wall"),
}


def inpaint_guide_figure(kind, caption):
    """Small drawing: a cup on a table, with the pink brush area for one mode."""
    brush = 'stroke="#ec4899" stroke-opacity="0.6" stroke-linecap="round" stroke-linejoin="round" fill="none"'
    table = '<path d="M30 118H210M52 118v42M188 118v42" stroke="#a16207" stroke-width="9" fill="none"/>'
    cup = ('<path d="M88 72h40v40q-20 10 -40 0z" fill="#3b82f6"/>'
           '<path d="M128 80q20 2 0 22" stroke="#3b82f6" stroke-width="6" fill="none"/>')
    paint = {
        "redo": f'<path d="M98 84l24 6l-24 10l26 6" stroke-width="16" {brush}/>',
        "change": f'<path d="M96 76h32l-34 18h40l-40 18h34M134 84v16" stroke-width="22" {brush}/>',
        "add": f'<path d="M152 80h30l-30 16h30l-30 14h30" stroke-width="20" {brush}/>',
        "remove": f'<path d="M92 66h34l-42 20h60l-62 20h60l-52 16h42" stroke-width="24" {brush}/>',
    }[kind]
    return (f'<figure><svg viewBox="0 0 240 170" role="img" aria-label="{caption}">'
            f'<rect width="240" height="170" rx="10" fill="#e5e7eb"/>{table}{cup}{paint}</svg>'
            f'<figcaption>{caption}</figcaption></figure>')


def inpaint_box_figure(marks, redone, caption):
    """Drawing for box mode: pink = what you paint, dashed blue = what gets redone."""
    cup = ('<path d="M95 60h44v52q-22 10 -44 0z" fill="#3b82f6"/>'
           '<path d="M139 70q24 3 0 28" stroke="#3b82f6" stroke-width="7" fill="none"/>')
    area = f'<g fill="#2563eb" fill-opacity="0.18" stroke="#1d4ed8" stroke-width="3" stroke-dasharray="7 5">{redone}</g>'
    brush = f'<g stroke="#ec4899" stroke-width="12" stroke-linecap="round" stroke-linejoin="round" fill="none">{marks}</g>'
    return (f'<figure><svg viewBox="0 0 240 170" role="img" aria-label="{caption}">'
            f'<rect width="240" height="170" rx="10" fill="#e5e7eb"/>{cup}{area if redone else ""}{brush}</svg>'
            f'<figcaption>{caption}</figcaption></figure>')


def inpaint_box_html():
    rect = '<rect x="84" y="50" width="90" height="74"/>'
    two_dots = '<path d="M90 56h1M168 118h1"/>'
    figures = "".join(inpaint_box_figure(*f) for f in [
        (two_dots, "", "1. You paint: just two dots, at opposite corners"),
        (two_dots, rect, "2. Box mode ON: everything inside the dashed box is redone, including the middle"),
        (two_dots, '<circle cx="90" cy="56" r="8"/><circle cx="168" cy="118" r="8"/>',
         "3. Box mode OFF: only the two dots are redone, so the cup stays"),
        ('<path d="M30 40l14 8M196 134l14 8"/>', '<rect x="24" y="34" width="192" height="114"/>',
         "Watch out: two marks far apart make ONE big box that includes everything between them"),
    ])
    return f"""<h3>Box mode (fill the rectangle around what I painted)</h3>
<p><b>You do not have to draw a box.</b> With box mode on (the default), the app takes the highest, lowest,
leftmost and rightmost points you painted, makes a rectangle from them, and redoes <b>everything inside it</b>.
A scribble, two corner dots or a drawn outline all give the same result if they reach the same edges.</p>
<div class="inpaint-guide-figures">{figures}</div>
<p><b>Example: change a cup into a teapot.</b> Choose <b>Change something</b>, leave box mode on, put one dot
above and left of the cup and one dot below and right of it (past the handle), type <i>blue cup</i> and
<i>red teapot</i>, and click <b>Inpaint Painted Area</b>.</p>
<ul>
<li><b>Turn it on</b> for whole objects: quick, and nothing in the middle gets missed.</li>
<li><b>Turn it off</b> when something next to or inside the shape must stay untouched, or to redo two separate
spots. Then paint every part you want redone: drawing only an outline does <b>not</b> include the inside.</li>
<li>The rectangle is made a little bigger by <b>Expand painted area</b>, and its edges are softened by <b>Blend edge softness</b>.</li>
</ul>"""


def inpaint_guide_html():
    figures = "".join(inpaint_guide_figure(*f) for f in [
        ("redo", "Redo: scribble over the part that looks wrong"),
        ("change", "Change: cover the whole object, plus room for the new shape"),
        ("add", "Add: paint an empty spot, as big as the new thing"),
        ("remove", "Remove: cover all of it, with a margin and its shadow"),
    ])
    rows = "".join(f"<tr><td><b>{m}</b></td><td>{o}</td><td>{p}</td><td>{d}</td></tr>" for m, o, p, d in [
        ("Redo area", "–", "<i>detailed hands, five fingers</i> (or leave blank)", "0.55"),
        ("Change something", "<i>blue cup</i>", "<i>red teapot</i>", "0.8"),
        ("Add something", "–", "<i>a slice of cake on a plate</i>", "0.9"),
        ("Remove something", "<i>cup</i>", "<i>wooden table top</i> (or leave blank)", "0.85"),
    ])
    return f"""<div class="inpaint-guide">
<h3>How to inpaint</h3>
<ol>
<li>Open <b>Overall History</b> and click an image. It appears in the inpaint editor on the right.</li>
<li>Choose <b>What to do</b>.</li>
<li>Paint over the area with your mouse. Hold the left button and drag.</li>
<li>Type what the boxes ask for, choose how many versions, and click <b>Inpaint Painted Area</b>.</li>
<li>Compare the versions with your current image, then use one or keep the existing one.</li>
</ol>
<h3>How to draw</h3>
<div class="inpaint-guide-figures">{figures}</div>
<ul>
<li>The drawings above show where to paint. With box mode on, the whole rectangle around your paint changes (see below). The paint colour does not matter, and you cannot draw shapes to be turned into art.</li>
<li>Brush size: use the brush button in the top-right corner of the editor.</li>
<li>Mistake: the ↺ button undoes the last stroke. <b>Reload Selected Image</b> clears all paint.</li>
<li>A rough scribble is fine.</li>
<li><b>Fill</b> (under the brush button) paints the whole rectangle around what you painted. Draw a rough box around a part, click <b>Fill</b>, and you see exactly what will be redone. The ↺ button takes the fill away again.</li>
</ul>
{inpaint_box_html()}
<h3>Examples</h3>
<table><tr><th>Mode</th><th>Object box</th><th>Prompt box</th><th>Denoise</th></tr>{rows}</table>
<h3>If the result is not right</h3>
<ul>
<li><b>Hardly anything changed:</b> raise Denoise strength by 0.1.</li>
<li><b>It does not fit the picture:</b> lower Denoise strength, or raise Surrounding context.</li>
<li><b>Edges are visible:</b> raise Blend edge softness or paint a wider area.</li>
<li><b>Traces of a removed object remain:</b> paint wider, including shadows and reflections.</li>
</ul>
</div>"""


def inpaint_region_candidates(
    selected_idx, history_list, editor_value, region_prompt, current_prompt,
    denoise, context_px, grow_px, feather_px, use_bbox, count,
    server_address, workflow_file,
    embedding_string, lora_string, lora_triggers, extra_lora, extra_lora_triggers,
    mode="Redo area", remove_what="", old_candidates=None, progress=gr.Progress()
):
    removing = mode == "Remove something"
    describing = mode in ("Change something", "Add something")  # the prompt box is the new content
    hist_skip = tuple(gr.skip() for _ in range(7))

    def warn(msg):
        return (gr.skip(), gr.skip(), msg) + hist_skip + candidate_skip()

    if selected_idx is None or selected_idx >= len(history_list):
        yield warn("⚠️ Please select an image from the History first.")
        return

    if describing and not (region_prompt or "").strip():
        yield warn("⚠️ Describe what should appear in the painted area first.")
        return

    entry = history_list[selected_idx]
    saved_paths = list(entry.get("saved_paths", []))
    src_path = next((p for p in reversed(saved_paths) if p and os.path.exists(p)), None)
    if not src_path:
        yield warn("⚠️ The full-size image file for this entry wasn't found on disk, so it can't be inpainted.")
        return

    painted = extract_painted_mask(editor_value)
    if painted is None or painted.getbbox() is None:
        yield warn("⚠️ Paint over the area you want redone first (use the brush in the editor).")
        return

    img = Image.open(src_path).convert("RGB")
    W, H = img.size
    if painted.size != (W, H):
        if abs(painted.width / painted.height - W / H) > 0.02:
            yield warn("⚠️ The editor image doesn't match the selected history entry. Click “Reload Selected Image” and paint again.")
            return
        painted = painted.resize((W, H), Image.NEAREST)

    try:
        with open(workflow_file, "r", encoding="utf-8") as f:
            base_workflow = json.load(f)
        base_workflow["4"]["inputs"]["ckpt_name"]
    except Exception as e:
        yield warn(f"Error: could not read checkpoint from '{workflow_file}': {e}")
        return

    # --- Build masks & crop box ---
    if use_bbox:
        sel = Image.new("L", (W, H), 0)
        sel.paste(255, painted.getbbox())
    else:
        sel = painted
    grown = grow_mask(sel, max(16, int(grow_px or 0)) if removing else int(grow_px or 0))
    l, t, r, b = grown.getbbox()
    ctx = int(context_px or 0)
    box = (max(0, l - ctx), max(0, t - ctx), min(W, r + ctx), min(H, b + ctx))
    cw, ch = box[2] - box[0], box[3] - box[1]

    scale = math.sqrt(INPAINT_TARGET_AREA / (cw * ch))
    scale = max(1.0, min(INPAINT_MAX_SCALE, scale))
    tw = max(64, int(round(cw * scale / 8)) * 8)
    th = max(64, int(round(ch * scale / 8)) * 8)
    print(f"[DEBUG INPAINT] Crop box {box} ({cw}x{ch}) -> sampled at {tw}x{th}")

    orig_crop = img.crop(box)
    source_crop = fill_from_surroundings(orig_crop, grown.crop(box)) if removing else orig_crop
    crop_img = source_crop.resize((tw, th), Image.LANCZOS)
    crop_mask = grown.crop(box).resize((tw, th), Image.BILINEAR).convert("RGB")
    fe = int(feather_px or 0)
    paste_mask = (grown.filter(ImageFilter.GaussianBlur(fe / 2.0)) if fe > 0 else grown).crop(box)

    # --- Prompt & LoRAs ---
    prompt_text = (region_prompt or "").strip() or (current_prompt or "").strip() or entry.get("prompt", "")
    final_lora_string, final_lora_triggers = combine_lora_args(
        lora_string, lora_triggers, extra_lora, extra_lora_triggers
    )
    cleaned_triggers = re.sub(r'<lora:[^>]+>', '', final_lora_triggers or "").strip()
    cleaned_triggers = re.sub(r'\s{2,}', ' ', cleaned_triggers).strip(', ')
    positive = prompt_text.strip().rstrip(",")
    if cleaned_triggers:
        positive += ", " + cleaned_triggers
    if embedding_string and embedding_string.strip():
        positive += ", " + embedding_string.strip()
    if describing:
        # The image's own prompt describes the old content, so only use the new description.
        positive = ", ".join(x for x in [
            region_prompt.strip().rstrip(","), cleaned_triggers, (embedding_string or "").strip()
        ] if x)
    if removing:
        # The image's own prompt would draw the object again, so only describe what belongs there.
        positive = (region_prompt or "").strip() or "background, scenery"
        if embedding_string and embedding_string.strip():
            positive += ", " + embedding_string.strip()
        final_lora_string = lora_string
    lora_files = [(f"{name}.safetensors", strength) for name, strength in parse_loras(final_lora_string)]

    try:
        count = max(1, min(MAX_CANDIDATES, int(count or 1)))
    except (TypeError, ValueError):
        count = 1

    # --- Upload crop + mask once ---
    yield (gr.skip(), gr.skip(), "Uploading region to ComfyUI...") + hist_skip + candidate_skip()
    try:
        tag = uuid.uuid4().hex[:10]
        image_name = upload_image_to_comfy(crop_img, f"inpaint_{tag}_img.png", server_address)
        mask_name = upload_image_to_comfy(crop_mask, f"inpaint_{tag}_mask.png", server_address)
    except Exception as e:
        yield warn(f"Error: could not upload to ComfyUI ({server_address}): {e}")
        return

    discard_candidate_batch(old_candidates)
    cand_dir = os.path.join(CANDIDATES_DIR, f"{int(time.time())}_{uuid.uuid4().hex[:6]}")
    os.makedirs(cand_dir, exist_ok=True)
    batch = {
        "dir": cand_dir,
        "history_idx": selected_idx,
        "entry_thumb": entry.get("thumb_path"),
        "entry_paths": saved_paths,
        "prompt": entry.get("prompt", ""),   # history keeps the original full prompt
        "total": count,
        "items": [],
        "mode": "inpaint",
        "target_last_only": True,
    }

    def snapshot():
        return dict(batch, items=list(batch["items"]))

    yield (
        (None, None, f"Starting {count} inpaint candidate{'s' if count != 1 else ''}...") + hist_skip +
        (snapshot(), [], gr.update(visible=True), candidate_status_md(0, count),
         resolve_entry_image_path(entry), None, None, CANDIDATE_PICK_HINT)
    )

    failed = 0
    last_status = ""
    for k in range(count):
        seed = random.randint(1, 1125899906842624)
        prefix = f"[Inpaint {k + 1}/{count}] "
        result_crop = None
        for preview, status, res in run_inpaint_crop(
            base_workflow, image_name, mask_name, positive, lora_files, seed, float(denoise),
            server_address, step_prefix=prefix, progress_obj=progress,
            base_prog=k / count, chunk_prog=1.0 / count,
            extra_negative=(remove_what or "").strip() if removing or mode == "Change something" else ""
        ):
            last_status = status
            if res is not None:
                result_crop = res
            yield (preview if preview is not None else gr.skip(), gr.skip(), status) + hist_skip + candidate_skip()

        if result_crop is None:
            failed += 1
            if str(last_status).startswith("Error"):
                break
            continue

        res_back = result_crop.resize((cw, ch), Image.LANCZOS)
        blended = Image.composite(res_back, orig_crop, paste_mask)
        full = img.copy()
        full.paste(blended, (box[0], box[1]))
        cand_path = os.path.join(cand_dir, f"cand_{k + 1:02d}_1.png")
        full.save(cand_path)
        thumb_path = save_candidate_thumbnail(full, cand_dir, k + 1)
        batch["items"].append({
            "index": k + 1, "paths": [cand_path], "thumb": thumb_path,
            "ks_seed": seed, "face_seed": None,
        })
        yield (
            (gr.skip(), full, f"{prefix}Done — {len(batch['items'])} of {count} ready.") + hist_skip +
            (snapshot(), candidate_gallery_value(batch), gr.skip(),
             candidate_status_md(len(batch["items"]), count),
             gr.skip(), gr.skip(), gr.skip(), gr.skip())
        )

    done = len(batch["items"])
    if done == 0:
        discard_candidate_batch(batch)
        yield (
            (gr.skip(), gr.skip(), f"⚠️ No inpaint candidates were produced. {last_status}") + hist_skip +
            candidate_reset_updates()
        )
        return

    gc.collect()
    yield (
        (gr.skip(), gr.skip(),
         f"🖌️ {done} inpaint candidate{'s' if done != 1 else ''} ready — pick one in the review panel below the Inspector, or keep your existing image.") +
        hist_skip +
        (snapshot(), candidate_gallery_value(batch), gr.update(visible=True),
         candidate_status_md(done, count, finished=True, failed=count - done),
         gr.skip(), gr.skip(), gr.skip(), gr.skip())
    )


# --- RE-RUN A WHOLE DAY OR BATCH ---
def review_outputs(batch, history):
    """Candidate panel values for one waiting batch."""
    idx = locate_history_index(history, batch)
    current = resolve_entry_image_path(history[idx]) if idx is not None else None
    title = history[idx].get("title", "") if idx is not None else ""
    head = f"**{batch['label']}** {title} · "
    return (batch, candidate_gallery_value(batch), gr.update(visible=True),
            head + candidate_status_md(len(batch["items"]), batch["total"], finished=True,
                                       failed=batch["total"] - len(batch["items"])),
            current, None, None, CANDIDATE_PICK_HINT)


def load_next_review(batch, queue, history):
    """After a decision (or Stop), show the next image that is waiting to be compared."""
    queue = list(queue or [])
    if batch is None:
        while queue:
            nxt = queue.pop(0)
            if locate_history_index(history, nxt) is not None:
                return review_outputs(nxt, history) + (queue,)
            discard_candidate_batch(nxt)
    return candidate_skip() + (gr.skip(),)


def discard_review_queue(batch, queue):
    for waiting in [batch] + list(queue or []):
        discard_candidate_batch(waiting)
    return ("🛡️ Discarded all waiting versions. Your images are unchanged.", []) + candidate_reset_updates()


def rerun_group(
    group_label, confirmed, versions, old_candidates, old_queue,
    server_address, workflow_file, prompt_node_id,
    embedding_string, lora_string, lora_triggers,
    resize_checkbox, save_mode_radio,
    progress=gr.Progress()
):
    versions = max(1, int(versions or 1))
    extra_skip = (gr.skip(),) * (1 + CANDIDATE_UI_OUTPUT_COUNT)  # review queue + candidate panel
    settings = (server_address, workflow_file, prompt_node_id, embedding_string,
                lora_string, lora_triggers, resize_checkbox, save_mode_radio)
    if versions == 1:
        for values in rerun_group_replace(group_label, confirmed, *settings, progress=progress):
            yield values + extra_skip
        return

    history = load_history()
    entries = history_groups(history).get(group_label)
    head = (gr.skip(),) * 2
    rest = (gr.skip(),) * 7  # selection, inspector, editor
    if not entries or not confirmed:
        msg = (f"⚠️ Tick the confirmation box to generate {len(entries) * versions} images."
               if entries else "⚠️ Choose a day or batch first.")
        yield head + (msg, gr.skip(), gr.skip()) + rest + extra_skip
        return

    for waiting in [old_candidates] + list(old_queue or []):
        discard_candidate_batch(waiting)
    yield (head + ("Starting...", history, gr.skip()) + rest[:-1] + (False, []) + candidate_reset_updates())

    final_lora_string, final_lora_triggers = combine_lora_args(lora_string, lora_triggers)
    total = len(entries)
    queue = []
    problem = ""
    for i, entry in enumerate(entries):
        saved_paths = list(entry.get("saved_paths") or [])
        n_paths = len(saved_paths) or (2 if save_mode_radio == "Save Both" else 1)
        cand_dir = os.path.join(CANDIDATES_DIR, f"{int(time.time())}_{uuid.uuid4().hex[:6]}")
        os.makedirs(cand_dir, exist_ok=True)
        batch = {
            "dir": cand_dir, "history_idx": None, "entry_thumb": entry.get("thumb_path"),
            "entry_paths": saved_paths, "prompt": entry.get("prompt", ""), "total": versions,
            "items": [], "label": f"Image {i + 1} of {total}",
        }
        status = ""
        for k in range(versions):
            ks_seed, face_seed = resolve_seed(-1), resolve_seed(-1)
            paths = [os.path.join(cand_dir, f"cand_{k + 1:02d}_{n + 1}.png") for n in range(n_paths)]
            base = det = None
            for preview_base, preview_det, status, _ in run_comfy_generation(
                entry.get("prompt", ""), server_address, workflow_file, prompt_node_id,
                embedding_string, final_lora_string, final_lora_triggers, ks_seed, face_seed,
                resize_image=resize_checkbox, save_mode=save_mode_radio, progress_obj=progress,
                step_prefix=f"[Image {i + 1}/{total}, version {k + 1}/{versions}] ",
                base_prog=(i * versions + k) / (total * versions), chunk_prog=1 / (total * versions),
                direct_filepaths=paths
            ):
                base = preview_base if preview_base is not None else base
                det = preview_det if preview_det is not None else det
                yield (base, det, status, gr.skip(), gr.skip()) + rest + extra_skip
            if str(status).startswith("Success") and any(os.path.exists(p) for p in paths):
                thumb = save_candidate_thumbnail(det or base, cand_dir, k + 1)
                batch["items"].append({"index": k + 1, "paths": paths, "thumb": thumb,
                                       "ks_seed": ks_seed, "face_seed": face_seed,
                                       "meta": (det or base).info.get("cupb_meta")})
            else:
                problem = status
                if str(status).startswith("Error"):
                    break
        if batch["items"]:
            queue.append(batch)
            # Stored after every image, so Stop keeps the versions that are already finished.
            yield head + (gr.skip(),) * 3 + rest + (list(queue),) + candidate_skip()
        else:
            discard_candidate_batch(batch)
        if str(problem).startswith("Error"):
            break

    gc.collect()
    if not queue:
        yield head + (f"⚠️ No versions were produced. {problem}", gr.skip(), gr.skip()) + rest + extra_skip
        return
    message = f"🎲 Versions ready for {len(queue)} of {total} images. Compare and choose below."
    if len(queue) < total:
        message += f" The rest are unchanged. {problem}"
    first, remaining = queue[0], queue[1:]
    yield head + (message, gr.skip(), gr.skip()) + rest + (remaining,) + review_outputs(first, history)


def rerun_group_replace(
    group_label, confirmed,
    server_address, workflow_file, prompt_node_id,
    embedding_string, lora_string, lora_triggers,
    resize_checkbox, save_mode_radio,
    progress=gr.Progress()
):
    """Re-generate every image of one day or batch. An image is only replaced after its new
    version was generated, so stopping or an error leaves the remaining images as they were."""
    keep = (gr.skip(),) * 2
    # image_base, image_detailed, status, history_state, history_gallery, selected idx,
    # inspector image, file badge, title, prompt, inpaint editor, confirm box
    def out(status, history=gr.skip(), gallery=gr.skip(), images=keep, done=False):
        cleared = (None, None, "", "", "", None) if done else (gr.skip(),) * 6
        return images + (status, history, gallery) + cleared + (False if done else gr.skip(),)

    entries = history_groups(load_history()).get(group_label)
    if not entries:
        yield out("⚠️ Choose a day or batch first.")
        return
    if not confirmed:
        yield out(f"⚠️ Tick the confirmation box to re-run {len(entries)} images.")
        return

    final_lora_string, final_lora_triggers = combine_lora_args(lora_string, lora_triggers)
    total = len(entries)
    done = 0
    problem = ""
    tmp_dir = os.path.join(HISTORY_DIR, f"rerun_tmp_{uuid.uuid4().hex[:6]}")

    for i, entry in enumerate(entries):
        os.makedirs(tmp_dir, exist_ok=True)
        saved_paths = list(entry.get("saved_paths") or [])
        n_paths = len(saved_paths) or (2 if save_mode_radio == "Save Both" else 1)
        tmp_paths = [os.path.join(tmp_dir, f"{i}_{k}.png") for k in range(n_paths)]
        last_base = last_det = None
        status = ""

        for preview_base, preview_det, status, _ in run_comfy_generation(
            entry.get("prompt", ""), server_address, workflow_file, prompt_node_id,
            embedding_string, final_lora_string, final_lora_triggers,
            resolve_seed(-1), resolve_seed(-1),
            resize_image=resize_checkbox, save_mode=save_mode_radio,
            progress_obj=progress, step_prefix=f"[Re-run {i + 1}/{total}] ",
            base_prog=i / total, chunk_prog=1 / total, direct_filepaths=tmp_paths
        ):
            last_base = preview_base if preview_base is not None else last_base
            last_det = preview_det if preview_det is not None else last_det
            yield out(status, images=(last_base, last_det))

        new_files = [(k, p) for k, p in enumerate(tmp_paths) if os.path.exists(p)]
        if not str(status).startswith("Success") or not new_files:
            problem = status
            if str(status).startswith("Error"):
                break
            continue

        # Read from disk again, so images generated in the meantime are not lost.
        history = load_history()
        idx = next((n for n, e in enumerate(history) if e.get("thumb_path") == entry.get("thumb_path")), None)
        if idx is None:
            problem = "An entry changed while re-running, so it was skipped."
            continue
        if saved_paths:
            final_paths = saved_paths
        else:
            final_paths = [f"upscaled_rerun_{uuid.uuid4().hex[:8]}_{k + 1}.png" for k in range(n_paths)]
        for k, tmp_path in new_files:
            backup_existing_file(final_paths[k])
            os.makedirs(os.path.dirname(final_paths[k]) or ".", exist_ok=True)
            shutil.move(tmp_path, final_paths[k])
        if not saved_paths:
            final_paths = [p for p in final_paths if os.path.exists(p)]

        updated = create_and_save_thumbnail(
            last_det or last_base, entry.get("prompt", ""), entry.get("title", ""), final_paths
        )
        history[idx] = keep_group(updated, history[idx])
        save_history(history)
        old_thumb = entry.get("thumb_path")
        if old_thumb and os.path.exists(old_thumb):
            os.remove(old_thumb)
        done += 1
        yield out(f"Re-ran {done} of {total}.", history, gr.update(value=format_history_for_gallery(history)))

    shutil.rmtree(tmp_dir, ignore_errors=True)
    gc.collect()
    history = load_history()
    message = f"✅ Re-ran {done} of {total} images. Previous versions are kept as '_old'."
    if done < total:
        message = f"⚠️ Re-ran {done} of {total} images; the others are unchanged. {problem}"
    # Empty the gallery first, so that every tile can be clicked again afterwards.
    yield out(message, history, gr.update(value=[]), done=True)
    time.sleep(0.2)
    yield out(message, history, gr.update(value=format_history_for_gallery(history)), done=True)


# --- CUSTOM STYLING & SHORTCUT SCRIPT ---
CUSTOM_CSS = """
.portrait-gallery .grid-wrap {
    max-height: 750px !important;
    overflow-y: auto !important;
    padding: 6px !important;
}

/* "Fill" button, under the brush icon in the paint editor */
.inpaint-editor .fill-box-btn {
    display: block;
    margin: 6px 0 0 auto;
    padding: 3px 10px;
    border-radius: var(--radius-sm, 4px);
    border: 1px solid var(--border-color-primary, #ccc);
    background: var(--background-fill-primary, #fff);
    color: var(--body-text-color, #222);
    font-size: 0.8rem;
    font-weight: 600;
    cursor: pointer;
    pointer-events: auto;
}

/* Keep the paint canvas laid out while its panel is closed */
#inpaint_accordion > .label-wrap:not(.open) + div {
    display: block !important;
    visibility: hidden;
    height: 0 !important;
    overflow: hidden;
}
.portrait-gallery button.thumbnail-item {
    aspect-ratio: 832 / 1216 !important;
    border-radius: 8px !important;
    overflow: hidden !important;
    border: 1px solid var(--border-color-primary, #333) !important;
    transition: transform 0.15s ease, border-color 0.15s ease, box-shadow 0.15s ease !important;
}
.portrait-gallery button.thumbnail-item:hover {
    transform: translateY(-2px) !important;
    border-color: var(--color-accent, #3b82f6) !important;
    box-shadow: 0 4px 12px rgba(0, 0, 0, 0.25) !important;
}
.portrait-gallery button.thumbnail-item.selected {
    border-color: #3b82f6 !important;
    box-shadow: 0 0 0 2px #3b82f6 !important;
}

.inspector-card {
    border: 1px solid var(--border-color-primary, #333) !important;
    border-radius: 10px !important;
    padding: 16px !important;
    background: var(--background-fill-secondary, #1a1a1a) !important;
}
.inspector-image {
    max-height: 75vh !important;
    display: flex !important;
    justify-content: center !important;
    align-items: center !important;
}
.inspector-image .image-container {
    height: auto !important;
    max-height: 75vh !important;
    overflow: visible !important;
    display: flex !important;
    justify-content: center !important;
    align-items: center !important;
}
.inspector-image img {
    max-height: 75vh !important;
    width: auto !important;
    max-width: 100% !important;
    aspect-ratio: 832 / 1216 !important;
    object-fit: contain !important;
    border-radius: 6px !important;
}

.preview-image img {
    object-fit: contain !important;
    max-height: 500px !important;
}

:fullscreen .inspector-image,
:-webkit-full-screen .inspector-image {
    max-height: 100vh !important;
    height: 100vh !important;
    background: #000 !important;
}
:fullscreen .inspector-image img,
:-webkit-full-screen .inspector-image img {
    max-height: 100vh !important;
    width: auto !important;
    object-fit: contain !important;
}

.file-badge {
    font-family: monospace !important;
    font-size: 0.85rem !important;
}
.title-badge input {
    font-weight: 600 !important;
    color: var(--color-accent, #3b82f6) !important;
}

.helper-chip {
    min-width: fit-content !important;
    font-size: 0.8rem !important;
    padding: 2px 8px !important;
}

.replace-status-text input {
    font-size: 0.82rem !important;
    color: var(--body-text-color-subdued, #999) !important;
}

/* --- Region inpaint editor: give the paint canvas room --- */
.inpaint-editor {
    min-height: 950px !important;
}
.inpaint-editor > div,
.inpaint-editor .image-container,
.inpaint-editor .image_editor_container {
    min-height: 950px !important;
}

/* --- Multi-candidate re-run --- */
.candidate-count-card {
    border: 1px dashed var(--border-color-primary, #444) !important;
    border-radius: 10px !important;
    padding: 10px 14px !important;
    background: var(--background-fill-primary, #111) !important;
}
.candidate-hint p {
    font-size: 0.85rem !important;
    color: var(--body-text-color-subdued, #999) !important;
    margin: 0 !important;
}
.candidate-panel {
    border: 1px solid var(--color-accent, #3b82f6) !important;
    border-radius: 12px !important;
    padding: 16px !important;
    margin-top: 12px !important;
    background: var(--background-fill-secondary, #1a1a1a) !important;
    box-shadow: 0 0 0 1px rgba(59, 130, 246, 0.25), 0 6px 22px rgba(0, 0, 0, 0.28) !important;
}
.compare-image img {
    max-height: 62vh !important;
    width: auto !important;
    max-width: 100% !important;
    aspect-ratio: 832 / 1216 !important;
    object-fit: contain !important;
    border-radius: 6px !important;
}
.compare-current {
    border: 1px solid var(--border-color-primary, #333) !important;
    border-radius: 8px !important;
}
.compare-selected {
    border: 2px solid #3b82f6 !important;
    border-radius: 8px !important;
}
.candidate-actions button {
    min-height: 52px !important;
    font-size: 1rem !important;
    font-weight: 600 !important;
}

/* --- Inpaint guide --- */
.inpaint-guide { max-width: 1000px; line-height: 1.6; }
.inpaint-guide ol { list-style: decimal; padding-left: 22px; }
.inpaint-guide ul { list-style: disc; padding-left: 22px; }
.inpaint-guide h3 { margin: 18px 0 8px; font-weight: 700; }
.inpaint-guide table { border-collapse: collapse; width: 100%; }
.inpaint-guide th, .inpaint-guide td { border: 1px solid var(--border-color-primary, #444); padding: 6px 10px; text-align: left; }
.inpaint-guide-figures { display: flex; flex-wrap: wrap; gap: 16px; }
.inpaint-guide figure { width: 240px; margin: 0; }
.inpaint-guide figcaption { font-size: 0.85rem; margin-top: 4px; }

/* --- Date/time bars in the history library (the tile caption only carries the label) --- */
.history-gallery .caption-label {
    display: none !important;
}
.history-gallery .grid-container {
    grid-template-rows: none !important;
    grid-auto-rows: max-content !important;
}
.history-gallery .history-bar {
    grid-column: 1 / -1;
    align-self: end;
    padding: 6px 10px;
    border-radius: 6px;
    border-left: 4px solid var(--color-accent, #3b82f6);
    background: var(--background-fill-secondary, #1a1a1a);
    color: var(--body-text-color, #ddd);
    font-size: 0.85rem;
    font-weight: 600;
}

/* --- History library fills the space next to the (taller) inspector --- */
.history-row {
    align-items: stretch !important;
}
.history-left-col {
    display: flex !important;
    flex-direction: column !important;
}
.portrait-gallery.history-gallery {
    position: relative !important;
    height: auto !important;
    min-height: 750px !important;
    flex: 1 1 auto !important;
}
.portrait-gallery.history-gallery .grid-wrap {
    position: absolute !important;
    inset: 0 !important;
    height: auto !important;
    max-height: none !important;
    overflow-y: auto !important;
}
"""

SHORTCUT_JS = """
() => {
    if (window.__shortcutsAttached) return;
    window.__shortcutsAttached = true;

    function triggerBtn(id) {
        const el = document.getElementById(id);
        if (!el) return;
        const btn = el.tagName === 'BUTTON' ? el : el.querySelector('button');
        if (btn) {
            btn.click();
        }
    }

    // ---------- Inpaint accordion: reload an image that changed while it was closed ----------
    let inpaintStale = false;
    document.addEventListener('click', function(e) {
        const box = document.getElementById('inpaint_accordion');
        const header = box && box.querySelector('.label-wrap');
        if (!header) return;
        const isOpen = function() { return header.classList.contains('open'); };
        if (header.contains(e.target)) {
            setTimeout(function() {
                if (isOpen() && inpaintStale) {
                    inpaintStale = false;
                    triggerBtn('inpaint_load_btn_id');
                }
            }, 300);
        } else if (!isOpen() && e.target.closest('.history-gallery button.thumbnail-item, .candidate-actions button')) {
            inpaintStale = true;
        }
    }, true);

    // ---------- Inpaint: "Fill" button under the brush icon ----------
    // Fills the rectangle around everything painted. It paints with the editor's own brush
    // (synthetic mouse strokes), so the fill counts for inpainting and Undo removes it.
    const nextFrame = function() { return new Promise(function(r) { requestAnimationFrame(function() { r(); }); }); };

    function alphaBounds(canvas) {
        const w = canvas.width, h = canvas.height;
        if (!w || !h) return null;
        const data = canvas.getContext('2d').getImageData(0, 0, w, h).data;
        let left = w, top = h, right = -1, bottom = -1;
        for (let y = 0; y < h; y++) {
            for (let x = 0; x < w; x++) {
                if (data[(y * w + x) * 4 + 3] > 20) {
                    if (x < left) left = x;
                    if (x > right) right = x;
                    if (y < top) top = y;
                    if (y > bottom) bottom = y;
                }
            }
        }
        return right < 0 ? null : { left: left, top: top, right: right + 1, bottom: bottom + 1 };
    }

    async function fillPaintedBox(editor, button) {
        const pad = editor.querySelector('canvas[key="interface"]');
        const mask = editor.querySelector('canvas[key="mask"]');
        const box = pad && mask ? alphaBounds(mask) : null;
        if (!box) {
            button.textContent = 'Paint first';
            setTimeout(function() { button.textContent = 'Fill'; }, 1500);
            return;
        }
        const rect = pad.getBoundingClientRect();
        const sx = rect.width / mask.width, sy = rect.height / mask.height;
        const send = function(type, x, y) {
            pad.dispatchEvent(new MouseEvent(type, { bubbles: true, cancelable: true,
                clientX: rect.left + x * sx, clientY: rect.top + y * sy }));
        };
        // The brush size isn't readable from the page, so measure the brush circle it draws.
        send('mousemove', (box.left + box.right) / 2, (box.top + box.bottom) / 2);
        await nextFrame();
        await nextFrame();
        const cursor = alphaBounds(pad);
        const brush = cursor ? (cursor.right - cursor.left) * mask.width / pad.width : 10 / sx;

        const inset = brush * 0.35;
        let x0 = box.left + inset, x1 = box.right - inset;
        let y0 = box.top + inset, y1 = box.bottom - inset;
        if (x0 > x1) x0 = x1 = (box.left + box.right) / 2;
        if (y0 > y1) y0 = y1 = (box.top + box.bottom) / 2;
        const rows = Math.max(1, Math.ceil((y1 - y0) / (brush * 0.6)));

        send('mousedown', x0, y0);
        for (let i = 0; i <= rows; i++) {
            const y = y0 + (y1 - y0) * i / rows;
            const ends = i % 2 ? [x1, x0] : [x0, x1];
            ends.forEach(function(x) {
                // Twice on each corner keeps the editor's curve smoothing from cutting it off.
                send('mousemove', x, y);
                send('mousemove', x, y);
            });
        }
        send('mouseup', rows % 2 ? x0 : x1, y1);
    }

    function addFillButtons() {
        document.querySelectorAll('.inpaint-editor').forEach(function(editor) {
            const brush = editor.querySelector('button[aria-label="Use brush"]');
            if (!brush || editor.querySelector('.fill-box-btn')) return;
            const wrap = brush.closest('.wrap');
            if (!wrap) return;
            const button = document.createElement('button');
            button.type = 'button';
            button.className = 'fill-box-btn';
            button.textContent = 'Fill';
            button.title = 'Fill the whole box around what you painted';
            button.addEventListener('click', function(e) {
                e.preventDefault();
                e.stopPropagation();
                fillPaintedBox(editor, button);
            });
            wrap.appendChild(button);
        });
    }
    new MutationObserver(addFillButtons).observe(document.body, { childList: true, subtree: true });
    addFillButtons();

    // ---------- Date/time bars in the history library ----------
    function drawHistoryBars() {
        document.querySelectorAll('.history-gallery .grid-container').forEach(function(grid) {
            let previous = null;
            const wanted = new Map();
            grid.querySelectorAll('button.thumbnail-item').forEach(function(tile) {
                const caption = tile.querySelector('.caption-label');
                const label = caption ? caption.textContent : '';
                if (label && label !== previous) wanted.set(tile, label);
                previous = label;
            });
            // Keep bars that are already correct, so the observer doesn't loop.
            grid.querySelectorAll('.history-bar').forEach(function(bar) {
                const tile = bar.nextElementSibling;
                if (tile && wanted.get(tile) === bar.textContent) wanted.delete(tile);
                else bar.remove();
            });
            wanted.forEach(function(label, tile) {
                const bar = document.createElement('div');
                bar.className = 'history-bar';
                bar.textContent = label;
                grid.insertBefore(bar, tile);
            });
        });
    }
    new MutationObserver(drawHistoryBars).observe(document.body, { childList: true, subtree: true, characterData: true });
    drawHistoryBars();

    // ---------- Candidate zoom / compare lightbox ----------
    function zoomSrc(id) {
        const img = document.querySelector('#' + id + ' img');
        return img && img.src ? img.src : null;
    }

    window.__zoomOpen = false;
    window.__zoomRight = null;

    window.__closeZoom = function() {
        const o = document.getElementById('__zoom_overlay');
        if (o) o.remove();
        window.__zoomOpen = false;
        window.__zoomRight = null;
    };

    window.__zoomStep = function(dir) {
        const thumbs = Array.from(document.querySelectorAll('#cand_gallery_id button.thumbnail-item'));
        if (!thumbs.length) return;
        let cur = thumbs.findIndex(function(t) { return t.classList.contains('selected'); });
        const n = thumbs.length;
        const next = cur < 0 ? 0 : (cur + dir + n) % n;
        const before = zoomSrc('cand_preview_img');
        thumbs[next].click();
        let tries = 0;
        const iv = setInterval(function() {
            tries++;
            const now = zoomSrc('cand_preview_img');
            if ((now && now !== before) || tries > 40) {
                clearInterval(iv);
                if (window.__zoomOpen && window.__zoomRight && now) {
                    window.__zoomRight.img.src = now;
                    window.__zoomRight.tag.textContent = 'Candidate ' + (next + 1) + ' of ' + n;
                }
            }
        }, 100);
    };

    window.openCandidateZoom = function() {
        window.__closeZoom();
        const leftSrc = zoomSrc('cand_existing_img');
        const rightSrc = zoomSrc('cand_preview_img');
        if (!leftSrc && !rightSrc) return;
        window.__zoomOpen = true;

        const overlay = document.createElement('div');
        overlay.id = '__zoom_overlay';
        overlay.style.cssText = 'position:fixed;top:0;left:0;right:0;bottom:0;z-index:100000;background:rgba(0,0,0,0.95);display:flex;flex-direction:column;color:#ddd;font-family:sans-serif;';

        const bar = document.createElement('div');
        bar.style.cssText = 'display:flex;justify-content:space-between;align-items:center;padding:8px 14px;font-size:14px;background:#111;gap:12px;';
        const help = document.createElement('span');
        help.textContent = 'Scroll = zoom  |  Drag = pan  |  Double-click = reset  |  Left / Right arrows = previous / next candidate  |  Esc = close';
        const closeBtn = document.createElement('button');
        closeBtn.textContent = 'Close (Esc)';
        closeBtn.style.cssText = 'padding:4px 12px;border-radius:6px;border:1px solid #666;background:#222;color:#eee;cursor:pointer;';
        closeBtn.onclick = function() { window.__closeZoom(); };
        bar.appendChild(help);
        bar.appendChild(closeBtn);

        const panes = document.createElement('div');
        panes.style.cssText = 'flex:1;display:flex;gap:6px;padding:6px;min-height:0;';

        function makePane(label, src) {
            const pane = document.createElement('div');
            pane.style.cssText = 'flex:1;position:relative;overflow:hidden;background:#000;border:1px solid #444;min-width:0;cursor:grab;';
            const tag = document.createElement('div');
            tag.textContent = label;
            tag.style.cssText = 'position:absolute;top:6px;left:8px;z-index:2;background:rgba(0,0,0,0.65);padding:2px 8px;border-radius:4px;font-size:13px;pointer-events:none;';
            const img = document.createElement('img');
            img.draggable = false;
            img.style.cssText = 'position:absolute;left:0;top:0;transform-origin:0 0;max-width:none;max-height:none;user-select:none;';
            if (src) img.src = src;
            pane.appendChild(img);
            pane.appendChild(tag);
            return { pane: pane, img: img, tag: tag };
        }

        const left = makePane('Current (kept if you skip)', leftSrc);
        const right = makePane(rightSrc ? 'Selected candidate' : 'Click a candidate thumbnail first', rightSrc);
        window.__zoomRight = right;
        panes.appendChild(left.pane);
        panes.appendChild(right.pane);
        overlay.appendChild(bar);
        overlay.appendChild(panes);
        document.body.appendChild(overlay);

        const st = { s: 1, tx: 0, ty: 0, fit: 1 };

        function apply() {
            const t = 'translate(' + st.tx + 'px,' + st.ty + 'px) scale(' + st.s + ')';
            left.img.style.transform = t;
            right.img.style.transform = t;
        }

        function reset() {
            const ref = (left.img.naturalWidth ? left : right);
            const nw = ref.img.naturalWidth, nh = ref.img.naturalHeight;
            if (!nw || !nh) return;
            const pw = left.pane.clientWidth, ph = left.pane.clientHeight;
            st.fit = Math.min(pw / nw, ph / nh);
            st.s = st.fit;
            st.tx = (pw - nw * st.s) / 2;
            st.ty = (ph - nh * st.s) / 2;
            apply();
        }

        left.img.onload = reset;
        right.img.addEventListener('load', function() { if (!left.img.naturalWidth) reset(); });
        setTimeout(reset, 50);
        window.addEventListener('resize', reset);

        [left, right].forEach(function(p) {
            p.pane.addEventListener('wheel', function(e) {
                e.preventDefault();
                const rect = p.pane.getBoundingClientRect();
                const cx = e.clientX - rect.left, cy = e.clientY - rect.top;
                const factor = Math.exp(-e.deltaY * 0.0018);
                const s2 = Math.min(Math.max(st.s * factor, st.fit * 0.5), Math.max(st.fit * 20, 8));
                const k = s2 / st.s;
                st.tx = cx - (cx - st.tx) * k;
                st.ty = cy - (cy - st.ty) * k;
                st.s = s2;
                apply();
            }, { passive: false });
            p.pane.addEventListener('dblclick', reset);
        });

        let dragging = false, lx = 0, ly = 0;
        overlay.addEventListener('mousedown', function(e) {
            if (e.target === closeBtn) return;
            dragging = true; lx = e.clientX; ly = e.clientY;
            e.preventDefault();
        });
        overlay.addEventListener('mousemove', function(e) {
            if (!dragging) return;
            st.tx += e.clientX - lx;
            st.ty += e.clientY - ly;
            lx = e.clientX; ly = e.clientY;
            apply();
        });
        overlay.addEventListener('mouseup', function() { dragging = false; });
        overlay.addEventListener('mouseleave', function() { dragging = false; });
    };

    // Clicking either compare image also opens the zoom view.
    document.addEventListener('click', function(e) {
        const t = e.target;
        if (t && t.tagName === 'IMG' && t.closest &&
            (t.closest('#cand_existing_img') || t.closest('#cand_preview_img'))) {
            window.openCandidateZoom();
        }
    });

    window.addEventListener('keydown', function(e) {
        // While the zoom view is open: Esc closes it (instead of stopping generation), arrows flip candidates.
        if (window.__zoomOpen) {
            if (e.key === 'Escape' || e.keyCode === 27) {
                e.preventDefault();
                e.stopPropagation();
                window.__closeZoom();
                return;
            }
            if (e.key === 'ArrowRight' || e.key === 'ArrowLeft') {
                e.preventDefault();
                e.stopPropagation();
                window.__zoomStep(e.key === 'ArrowRight' ? 1 : -1);
                return;
            }
        }

        // Esc: trigger stop
        if (e.key === 'Escape' || e.keyCode === 27) {
            e.preventDefault();
            e.stopPropagation();
            triggerBtn('stop_btn_id');
        }

        // Backslash (\): trigger Re-run (Edited)
        if (e.key === '\\\\' || e.code === 'Backslash' || e.keyCode === 220) {
            e.preventDefault();
            e.stopPropagation();
            triggerBtn('rerun_diff_btn_id');
        }
    }, true);
}
"""

INITIAL_HISTORY = load_history()

with gr.Blocks(theme=gr.themes.Soft(), css=CUSTOM_CSS) as demo:
    gr.Markdown("# 🎨 ComfyUI Advanced Generator")

    history_state = gr.State(INITIAL_HISTORY)
    latest_results_state = gr.State([])
    selected_history_idx = gr.State(None)
    batch_saved_paths_state = gr.State([])
    candidates_state = gr.State(None)
    review_queue_state = gr.State([])
    cand_selected_idx = gr.State(None)

    with gr.Accordion("⚙️ Settings & Adjustments (Click to expand)", open=False):
        gr.Markdown("### 🔗 Models & Prompt Additions")
        with gr.Row():
            lora_input = gr.Textbox(value="", label="LoRA Filenames (Comma separated)", placeholder="e.g. lora1.safetensors", scale=1)
            lora_triggers_input = gr.Textbox(value="", label="All LoRA Triggers", placeholder="e.g. jirai kei, shirt, red eyes", scale=2)
            embedding_input = gr.Textbox(value="embedding:lazypos,", label="Embeddings", scale=1)
        with gr.Accordion("🎚️ LoRA Picker", open=False):
            with gr.Row():
                lora_refresh_btn = gr.Button("🔄 Refresh LoRA List", scale=1)
                lora_status = gr.Textbox(show_label=False, interactive=False, scale=3)
            lora_names, lora_strengths = [], []
            for row_number in range(LORA_ROWS):
                with gr.Row():
                    lora_names.append(gr.Dropdown(choices=[], label=f"LoRA {row_number + 1}", value=None,
                                                  allow_custom_value=True, interactive=True, scale=3))
                    lora_strengths.append(gr.Slider(-2, 2, value=1, step=0.05, label="Strength", scale=2))
            gr.Markdown("The picker fills the LoRA box above as `name:strength`. Clear a name to remove it.")
        negative_input = gr.Textbox(
            label="Negative Prompt (what you don't want)", placeholder="e.g. text, watermark, blurry", lines=2,
            info="Added to the negative prompt in your workflow."
        )

        gr.Markdown("### 📂 Output & Connection Settings")
        with gr.Row():
            resize_checkbox = gr.Checkbox(label="Resize output images to 33.33%", value=True, scale=1)
            save_mode_radio = gr.Radio(["Save Both", "Save Base Only", "Save FaceDetailer Only"], label="What to save to disk", value="Save FaceDetailer Only", scale=2)

        with gr.Row():
            batch_prefix_input = gr.Textbox(label="Batch Folder Prefix", placeholder="e.g. 'Greeting'", value="Greeting")
            batch_start_number_input = gr.Number(label="Start Folder Number At", value=1, precision=0, minimum=0, info="First folder is Prefix + this number (e.g. 15 gives Greeting15, Greeting16, ...)")
            custom_filename_input = gr.Textbox(label="Custom Base Filename", placeholder="e.g. 'File' (saves as File_1.png)", value="File")

        gr.Markdown("### 🔗 Batch URL Settings")
        with gr.Row():
            character_name_input = gr.Textbox(label="Character Name", placeholder="e.g. CharacterName", value="", scale=1)
            base_url_input = gr.Textbox(label="Image Server Base URL", placeholder="e.g. http://localhost:4488/Images", value="", scale=2)

        gr.Markdown("### 💡 Illustrious Prompt Helper Settings")
        with gr.Row():
            enable_prompt_helper = gr.Checkbox(label="Enable Illustrious Prompt Helper", value=True)

        gr.Markdown("### 🧹 Clean Up _old Images")
        gr.Markdown("Removes previous versions (files ending in `_old`) from a folder **and all its subfolders**. "
                    "Revert no longer works for images whose `_old` file is deleted.")
        with gr.Row():
            cleanup_folder_input = gr.Textbox(label="Folder", value=os.getcwd(), placeholder="Empty = the app's own folder", scale=4)
            cleanup_browse_btn = gr.Button("📁 Browse", scale=1)
        cleanup_find_btn = gr.Button("🔍 Find _old Images")
        cleanup_status = gr.Textbox(label="Result", interactive=False, lines=4, max_lines=20)
        cleanup_confirm = gr.Checkbox(label="Yes, move these images to the Recycle Bin", value=False)
        cleanup_delete_btn = gr.Button("🗑️ Delete Found _old Images", variant="stop")
        cleanup_found = gr.State([])

        cleanup_browse_btn.click(
            fn=browse_for_folder, inputs=[cleanup_folder_input], outputs=[cleanup_folder_input, cleanup_status]
        )
        cleanup_find_btn.click(
            fn=find_old_images, inputs=[cleanup_folder_input], outputs=[cleanup_found, cleanup_status]
        ).then(fn=lambda: False, inputs=None, outputs=[cleanup_confirm], queue=False)
        # Another folder needs a new search.
        cleanup_folder_input.change(
            fn=lambda: ([], False), inputs=None, outputs=[cleanup_found, cleanup_confirm], queue=False
        )
        cleanup_delete_btn.click(
            fn=delete_old_images, inputs=[cleanup_found, cleanup_confirm],
            outputs=[cleanup_found, cleanup_confirm, cleanup_status]
        )

        with gr.Accordion("Advanced Connection Setup", open=False):
            with gr.Row():
                server_addr_input = gr.Textbox(value="127.0.0.1:8188", label="Server Address")
                workflow_file_input = gr.Textbox(value="workflow_api.json", label="Workflow File")
                node_id_input = gr.Textbox(value="21", label="Prompt Node ID")

    with gr.Accordion("💾 Backup & Restore", open=False):
        gr.Markdown("A backup holds your history and settings. Your workflow file is not included.")
        with gr.Row():
            backup_images_check = gr.Checkbox(label="Include full-size images (larger file)", value=True)
            backup_btn = gr.Button("📦 Make Backup")
        backup_file = gr.File(label="Download backup", interactive=False)
        restore_file = gr.File(label="Backup to restore (.zip)", file_types=[".zip"])
        restore_btn = gr.Button("♻️ Restore This Backup")
        backup_status = gr.Textbox(label="Status", interactive=False, lines=2)

    # --- Seed Controls ---
    gr.Markdown("### 🎲 Generation Seeds")
    with gr.Row():
        with gr.Column():
            gr.Markdown("**KSampler — Node 98**")
            with gr.Row():
                ksampler_seed_input = gr.Number(label="Seed (-1 for Random)", value=-1, precision=0, scale=3)
                ksampler_seed_control = gr.Radio(["randomize", "fixed", "increment", "decrement"], label="Control after generate", value="randomize", scale=2)
        with gr.Column():
            gr.Markdown("**FaceDetailer — Node 99**")
            with gr.Row():
                face_seed_input = gr.Number(label="Seed (-1 for Random)", value=-1, precision=0, scale=3)
                face_seed_control = gr.Radio(["randomize", "fixed", "increment", "decrement"], label="Control after generate", value="randomize", scale=2)

        with gr.Row():
            unload_btn = gr.Button("🗑️ Unload Models & Free VRAM", variant="stop")
            unload_status = gr.Textbox(label="Unload Status", interactive=False, scale=3)
        unload_btn.click(fn=unload_models, inputs=[server_addr_input], outputs=[unload_status])

    with gr.Tabs():
        with gr.Tab("Single Generation"):
            single_prompt_input = gr.Textbox(label="Positive Prompt", lines=4, placeholder="A beautiful landscape painting...")
            single_gen_btn = gr.Button("Generate Single Image", variant="primary")

        with gr.Tab("Batch Generation"):
            gr.Markdown("**Instructions:** Paste multiple prompts below. Supports labeled formats (e.g., `Greeting 1: <prompt>`) or regular prompts separated by blank lines.")
            batch_prompt_input = gr.Textbox(label="Multiple Prompts", lines=10, placeholder="First Message (Main Greeting):\nmasterpiece, ...\n\nAlternate Greeting 1:\nmasterpiece, ...")
            with gr.Accordion("🔍 Replace a Word in All Prompts", open=False):
                with gr.Row():
                    batch_find_input = gr.Textbox(label="Find Word", placeholder="e.g. table", lines=1)
                    batch_replace_input = gr.Textbox(label="Replace With", placeholder="e.g. chair", lines=1)
                with gr.Row():
                    batch_whole_word_check = gr.Checkbox(label="Whole Words Only", value=True)
                    batch_case_check = gr.Checkbox(label="Case Sensitive", value=False)
                    batch_replace_btn = gr.Button("🔄 Replace in Batch Prompts", variant="secondary")
                batch_replace_status = gr.Textbox(label="Status", interactive=False, lines=1, elem_classes=["replace-status-text"])

            batch_replace_btn.click(
                fn=replace_text_in_prompt,
                inputs=[batch_prompt_input, batch_find_input, batch_replace_input, batch_case_check, batch_whole_word_check],
                outputs=[batch_prompt_input, batch_replace_status],
                queue=False
            )

            batch_versions_slider = gr.Slider(
                1, 10, value=1, step=1, label="Versions per prompt",
                info="2 or more: compare them under Overall History when the batch is done. Version 1 is saved to the folder until you pick another."
            )
            batch_gen_btn = gr.Button("Run Batch Process", variant="primary")
            batch_resume_btn = gr.Button("⏯️ Resume Stopped Batch")
            gr.Markdown("Resume continues the last unfinished batch with its original settings. "
                        "Running a new batch replaces it.")

        with gr.Tab("Compare Grid"):
            gr.Markdown("Make the same prompt with the same seed while changing one or two settings. "
                        "Grid images are not added to your history or output folders.")
            grid_prompt = gr.Textbox(label="Prompt", lines=3)
            with gr.Row():
                grid_x_kind = gr.Dropdown(GRID_AXES[1:], value="LoRA strength", label="Across: change")
                grid_x_values = gr.Textbox(label="Values (comma separated)", value="0.4, 0.7, 1.0")
                grid_x_lora = gr.Dropdown(choices=[], label="LoRA (for LoRA strength)", allow_custom_value=True, interactive=True)
            with gr.Row():
                grid_y_kind = gr.Dropdown(GRID_AXES, value="(none)", label="Down: change")
                grid_y_values = gr.Textbox(label="Values (comma separated)", placeholder="e.g. 4, 5.5, 7")
                grid_y_lora = gr.Dropdown(choices=[], label="LoRA (for LoRA strength)", allow_custom_value=True, interactive=True)
            grid_seed = gr.Number(label="Seed (-1 for random, same for every image)", value=-1, precision=0)
            grid_btn = gr.Button("🔳 Make Grid", variant="primary")
            grid_status = gr.Textbox(label="Grid Status", interactive=False)
            grid_image = gr.Image(label="Grid", interactive=False)
            grid_file = gr.File(label="Download full grid", interactive=False)

        with gr.Tab("Inpaint Guide"):
            gr.HTML(inpaint_guide_html())

        with gr.Tab("Overall History"):
            gr.Markdown("Select any image from your gallery strip to load it uncropped, examine its prompt, regenerate, or revert.")
            with gr.Row(equal_height=False, elem_classes=["history-row"]):
                with gr.Column(scale=5, elem_classes=["history-left-col"]):
                    gr.Markdown("**🖼️ Generation Library**")
                    history_reload_btn = gr.Button("🔃 Reload History", size="sm")
                    show_reviews_btn = gr.Button("🎲 Compare Waiting Versions", size="sm")
                    with gr.Accordion("🗂️ Day / Batch Actions", open=False):
                        group_dropdown = gr.Dropdown(choices=[], label="Day or batch", interactive=True)
                        with gr.Row():
                            group_find_input = gr.Textbox(label="Find Word", placeholder="e.g. table", lines=1)
                            group_replace_input = gr.Textbox(label="Replace With", placeholder="e.g. chair", lines=1)
                        with gr.Row():
                            group_whole_word = gr.Checkbox(label="Whole Words Only", value=True)
                            group_case = gr.Checkbox(label="Case Sensitive", value=False)
                        group_replace_btn = gr.Button("🔄 Replace in These Prompts", variant="secondary")
                        group_versions = gr.Slider(
                            1, 10, value=1, step=1, label="Versions per image",
                            info="1 = replace right away. 2+ = compare with the current image and choose, one image at a time."
                        )
                        group_confirm = gr.Checkbox(label="Yes, re-run every image in this day / batch", value=False)
                        group_rerun_btn = gr.Button("🔁 Re-run Whole Day / Batch", variant="primary")
                        group_status = gr.Textbox(label="Status", interactive=False, lines=2)
                    history_gallery = gr.Gallery(
                        label="History Browser",
                        value=format_history_for_gallery(INITIAL_HISTORY),
                        columns=3,
                        height=750,
                        object_fit="contain",
                        show_label=False,
                        allow_preview=False,
                        elem_classes=["portrait-gallery", "history-gallery"]
                    )

                with gr.Column(scale=6, elem_classes=["inspector-card"]):
                    gr.Markdown("**🔍 Asset Inspector (Uncropped 832×1216 Preview)**")
                    selected_full_image_view = gr.Image(
                        label="Active Selection",
                        type="filepath",
                        interactive=False,
                        elem_classes=["inspector-image"]
                    )
                    selected_file_path_view = gr.Textbox(
                        label="Target File Location",
                        interactive=False,
                        lines=1,
                        elem_classes=["file-badge"],
                        placeholder="Click an image on the left to see file info..."
                    )
                    selected_title_view = gr.Textbox(
                        label="Prompt Title / Category",
                        interactive=False,
                        lines=1,
                        elem_classes=["title-badge"],
                        placeholder=""
                    )
                    with gr.Accordion("🎲 Seed & Settings", open=False):
                        selected_meta_view = gr.Textbox(label="Seed & Settings", interactive=False, lines=3, show_copy_button=True)
                        use_meta_btn = gr.Button("🎯 Use These Seeds & Settings in Single Generation", size="sm")
                    selected_prompt_view = gr.Textbox(
                        label="Prompt (Editable) — Shortcut: \\ key to Re-run",
                        interactive=True,
                        lines=4,
                        show_copy_button=True,
                        placeholder="Select an image from the library on the left..."
                    )

                    # --- REPLACE PROMPT PART FEATURE ---
                    with gr.Accordion("🔍 Find & Replace in Prompt", open=False):
                        with gr.Row():
                            find_part_input = gr.Textbox(
                                label="Find Tag / Phrase",
                                placeholder="e.g. cute outfit",
                                lines=1,
                                scale=2
                            )
                            replace_part_input = gr.Textbox(
                                label="Replace With",
                                placeholder="e.g. pleated skirt, pastel sweater, knee-high socks, Mary Jane shoes",
                                lines=1,
                                scale=3
                            )
                        with gr.Row():
                            case_sensitive_check = gr.Checkbox(label="Case Sensitive", value=False, scale=1)
                            execute_replace_btn = gr.Button("🔄 Replace in Prompt", variant="secondary", scale=2)
                        replace_status_view = gr.Textbox(label="Status", interactive=False, lines=1, elem_classes=["replace-status-text"])

                    execute_replace_btn.click(
                        fn=replace_text_in_prompt,
                        inputs=[selected_prompt_view, find_part_input, replace_part_input, case_sensitive_check],
                        outputs=[selected_prompt_view, replace_status_view],
                        queue=False
                    )

                    with gr.Row():
                        inspector_extra_lora = gr.Textbox(
                            label="Additional LoRA Filename(s)",
                            placeholder="e.g. my-style-lora",
                            lines=1,
                            scale=2
                        )
                        inspector_extra_triggers = gr.Textbox(
                            label="Additional LoRA Triggers",
                            placeholder="e.g. trigger word, blush",
                            lines=1,
                            scale=3
                        )

                    with gr.Column(elem_classes=["candidate-count-card"]):
                        cand_count_slider = gr.Slider(
                            minimum=1, maximum=MAX_CANDIDATES, value=1, step=1,
                            label="🎲 Candidates per Re-run",
                            info="1 = replace the image right away (classic). 2+ = generate that many variations, then pick the best one — or keep your existing image."
                        )
                        cand_mode_hint = gr.Markdown(
                            "Classic mode: the re-run buttons replace the image immediately (previous version kept as `_old`).",
                            elem_classes=["candidate-hint"]
                        )

                    with gr.Row():
                        rerun_same_btn = gr.Button("🔄 Re-run (Same)", variant="secondary")
                        rerun_diff_btn = gr.Button("✏️ Re-run (Edited)", variant="secondary", elem_id="rerun_diff_btn_id")
                        rerun_lora_btn = gr.Button("✨ Re-run (+ Extra LoRA)", variant="primary")
                        revert_btn = gr.Button("↩️ Revert", variant="stop")

                    # --- REGION INPAINT ---
                    with gr.Accordion("🖌️ Inpaint a Region", open=False, elem_id="inpaint_accordion"):
                        gr.Markdown(
                            "Paint over the part you want redone (e.g. the hands). A rough scribble is fine — "
                            "with *box mode* on it's turned into a rectangle around everything you painted. "
                            "Only that area is regenerated and blended back in. "
                            "and you always review the result before your image is replaced. "
                            "Extra LoRA fields above (e.g. a hands LoRA) are applied too."
                        )
                        inpaint_editor = gr.Image(
                            label="Paint the area to redo",
                            source="upload", tool="sketch", type="pil", interactive=True,
                            height=950, elem_classes=["inpaint-editor"]
                        )
                        inpaint_load_btn = gr.Button("📥 Reload Selected Image (clears painting)", size="sm", elem_id="inpaint_load_btn_id")
                        inpaint_mode = gr.Radio(
                            INPAINT_MODES, value="Redo area", label="What to do"
                        )
                        inpaint_remove_what = gr.Textbox(
                            label="What are you removing? (optional, helps keep it away)",
                            placeholder="e.g. chair", lines=1, visible=False
                        )
                        inpaint_count = gr.Slider(
                            1, MAX_CANDIDATES, value=2, step=1, label="How many versions to generate",
                            info="Compare them with your current image in the panel below, then choose."
                        )
                        inpaint_prompt = gr.Textbox(
                            label="Region prompt (optional)",
                            placeholder="e.g. detailed hands, five fingers, holding a cup — leave blank to use the prompt above",
                            lines=2
                        )
                        with gr.Row():
                            inpaint_denoise = gr.Slider(
                                0.2, 1.0, value=0.55, step=0.05, label="Denoise strength",
                                info="Lower = closer to the original, higher = bigger changes."
                            )
                            inpaint_context = gr.Slider(
                                0, 256, value=48, step=4, label="Context padding (px)",
                                info="Surrounding area the model can see for coherence."
                            )
                        with gr.Row():
                            inpaint_grow = gr.Slider(0, 64, value=8, step=2, label="Expand painted area (px)")
                            inpaint_feather = gr.Slider(0, 64, value=12, step=2, label="Edge blend (px)")
                        inpaint_use_bbox = gr.Checkbox(label="Box mode (fill the rectangle around what I painted)", value=True,
                                                       info="On: paint two opposite corners and the whole rectangle is redone. Off: only the paint is redone. See Inpaint Guide.")
                        inpaint_btn = gr.Button("🖌️ Inpaint Painted Area", variant="primary")

                        def change_inpaint_mode(mode):
                            denoise, object_label, object_example, prompt_label, prompt_example = INPAINT_MODE_UI[mode]
                            return (
                                gr.update(visible=object_label is not None, value="",
                                          label=object_label or "", placeholder=object_example),
                                gr.update(value=denoise),
                                gr.update(label=prompt_label, placeholder=prompt_example, value=""),
                            )

                        inpaint_mode.change(
                            fn=change_inpaint_mode, inputs=[inpaint_mode],
                            outputs=[inpaint_remove_what, inpaint_denoise, inpaint_prompt], queue=False
                        )

            history_gallery.select(
                fn=on_history_selected,
                inputs=[history_state],
                outputs=[selected_title_view, selected_prompt_view, selected_history_idx, selected_full_image_view, selected_file_path_view],
                queue=False
            )
            history_gallery.select(
                fn=load_editor_from_select,
                inputs=[history_state],
                outputs=[inpaint_editor]
            )

            # --- CANDIDATE REVIEW PANEL (hidden until a multi-candidate re-run starts) ---
            with gr.Column(visible=False, elem_classes=["candidate-panel"]) as cand_panel:
                gr.Markdown("### 🎲 Pick the Best Candidate")
                cand_status = gr.Markdown("")
                with gr.Row(equal_height=False):
                    with gr.Column(scale=5):
                        cand_gallery = gr.Gallery(
                            label="Candidates",
                            columns=4,
                            height=640,
                            object_fit="contain",
                            show_label=False,
                            allow_preview=False,
                            elem_id="cand_gallery_id",
                            elem_classes=["portrait-gallery"]
                        )
                    with gr.Column(scale=5):
                        with gr.Row(equal_height=False):
                            cand_existing_image = gr.Image(
                                label="Current (kept if you skip)",
                                type="filepath",
                                interactive=False,
                                elem_id="cand_existing_img",
                                elem_classes=["compare-image", "compare-current"]
                            )
                            cand_preview_image = gr.Image(
                                label="Selected Candidate",
                                type="filepath",
                                interactive=False,
                                elem_id="cand_preview_img",
                                elem_classes=["compare-image", "compare-selected"]
                            )
                        cand_pick_info = gr.Markdown(CANDIDATE_PICK_HINT)
                with gr.Row(elem_classes=["candidate-actions"]):
                    cand_zoom_btn = gr.Button("🔍 Zoom Up Close (side by side)", variant="secondary", scale=1)
                    cand_use_btn = gr.Button("✅ Use Selected Candidate", variant="primary", scale=2)
                    cand_keep_btn = gr.Button("🛡️ Keep Existing", variant="secondary", scale=1)
                    cand_discard_all_btn = gr.Button("✖️ Discard All Waiting", variant="stop", scale=1)

    # --- ILLUSTRIOUS PROMPT HELPER COMPONENT ---
    with gr.Accordion("💡 Illustrious Prompt Helper", open=False, visible=True) as prompt_helper_accordion:
        target_prompt_choice = gr.Radio(
            ["Single Prompt", "Batch Prompts", "Inspector (Edited) Prompt"],
            value="Single Prompt",
            label="Target Field to Append/Prepend Tags"
        )
        with gr.Row():
            quality_preset = gr.Dropdown(
                choices=["Illustrious Default", "Illustrious Cinematic", "Illustrious Minimal"],
                value="Illustrious Default",
                label="Quality Preset (Prepends standard Illustrious tags)",
                scale=3
            )
            apply_preset_btn = gr.Button("✨ Prepend Quality Tags", scale=1)

        gr.Markdown("**Quick Quality / Rating Tags**")
        with gr.Row():
            btn_tag_masterpiece = gr.Button("masterpiece, best quality, very aesthetic, absurdres", size="sm", elem_classes=["helper-chip"])
            btn_tag_safe = gr.Button("general, safe", size="sm", elem_classes=["helper-chip"])
            btn_tag_sensitive = gr.Button("sensitive, mildly suggestive", size="sm", elem_classes=["helper-chip"])
            btn_tag_nsfw = gr.Button("nsfw, explicit", size="sm", elem_classes=["helper-chip"])

        gr.Markdown("**Composition & Lighting Tags**")
        with gr.Row():
            btn_tag_portrait = gr.Button("portrait, close-up", size="sm", elem_classes=["helper-chip"])
            btn_tag_cowboy = gr.Button("cowboy shot", size="sm", elem_classes=["helper-chip"])
            btn_tag_fullbody = gr.Button("full body", size="sm", elem_classes=["helper-chip"])
            btn_tag_cinematic = gr.Button("cinematic lighting, ray tracing", size="sm", elem_classes=["helper-chip"])
            btn_tag_detailed_bg = gr.Button("detailed background, depth of field", size="sm", elem_classes=["helper-chip"])

        def route_append_tag(target, tag, s_p, b_p, i_p):
            if target == "Single Prompt":
                return append_tag_to_text(s_p, tag), b_p, i_p
            elif target == "Batch Prompts":
                return s_p, append_tag_to_text(b_p, tag), i_p
            else:
                return s_p, b_p, append_tag_to_text(i_p, tag)

        def route_prepend_preset(target, preset, s_p, b_p, i_p):
            if target == "Single Prompt":
                return prepend_quality_tags(s_p, preset), b_p, i_p
            elif target == "Batch Prompts":
                return s_p, prepend_quality_tags(b_p, preset), i_p
            else:
                return s_p, b_p, prepend_quality_tags(i_p, preset)

        helper_targets = [single_prompt_input, batch_prompt_input, selected_prompt_view]

        apply_preset_btn.click(
            fn=route_prepend_preset,
            inputs=[target_prompt_choice, quality_preset] + helper_targets,
            outputs=helper_targets,
            queue=False
        )

        chip_buttons = [
            (btn_tag_masterpiece, "masterpiece, best quality, very aesthetic, absurdres"),
            (btn_tag_safe, "general, safe"),
            (btn_tag_sensitive, "sensitive, mildly suggestive"),
            (btn_tag_nsfw, "nsfw, explicit"),
            (btn_tag_portrait, "portrait, close-up"),
            (btn_tag_cowboy, "cowboy shot"),
            (btn_tag_fullbody, "full body"),
            (btn_tag_cinematic, "cinematic lighting, ray tracing"),
            (btn_tag_detailed_bg, "detailed background, depth of field"),
        ]

        for btn, tag_text in chip_buttons:
            btn.click(
                fn=route_append_tag,
                inputs=[target_prompt_choice, gr.State(tag_text)] + helper_targets,
                outputs=helper_targets,
                queue=False
            )

    enable_prompt_helper.change(
        fn=lambda enabled: gr.update(visible=enabled),
        inputs=[enable_prompt_helper],
        outputs=[prompt_helper_accordion],
        queue=False
    )

    # --- Stop / Interrupt Controls ---
    with gr.Row():
        stop_btn = gr.Button("🛑 Stop / Interrupt Current Job (Esc)", variant="stop", scale=2, elem_id="stop_btn_id")

    status_output = gr.Textbox(label="Generation Status", interactive=False)

    with gr.Row():
        with gr.Column():
            image_base_out = gr.Image(label="Live Preview / Final Upscaled Base", height=500, elem_classes=["preview-image"])
        with gr.Column():
            image_detailed_out = gr.Image(label="Final Upscaled + FaceDetailer", height=500, elem_classes=["preview-image"])

    with gr.Column(visible=False) as latest_results_col:
        gr.Markdown("---")
        gr.Markdown("### 🖼️ Latest Batch Results")
        gr.Markdown("Review your most recent generations below. Click the expand icon to inspect in full resolution.")

        latest_gallery = gr.Gallery(label="Results", columns=3, height=600, object_fit="contain", show_label=False, elem_classes=["portrait-gallery"])
        latest_title_view = gr.Textbox(label="Prompt Title / Category", interactive=False, lines=1, elem_classes=["title-badge"], placeholder="")
        latest_prompt_view = gr.Textbox(label="Prompt Used for Selected Image", interactive=False, lines=4, show_copy_button=True, placeholder="Click an image in the batch gallery to view its prompt...")

        latest_gallery.select(
            fn=show_latest_prompt,
            inputs=[latest_results_state],
            outputs=[latest_title_view, latest_prompt_view],
            queue=False
        )

        with gr.Row():
            zip_download_btn = gr.Button("📦 Package Batch into .zip", variant="primary", scale=1)
            batch_zip_file = gr.File(label="Download Generated Batch Archive", interactive=False, scale=2)
        zip_status = gr.Textbox(label="Zip Status", interactive=False)

        zip_download_btn.click(
            fn=create_batch_zip,
            inputs=[batch_saved_paths_state],
            outputs=[batch_zip_file, zip_status],
            queue=False
        )

        gr.Markdown("---")
        gr.Markdown("### 🔗 Batch Image URLs")
        gr.Markdown("Copy these into your project. Each line is one prompt's image in order.")
        batch_url_output = gr.Textbox(
            label="Generated URLs",
            interactive=False,
            lines=8,
            show_copy_button=True,
            placeholder="URLs will appear here when the batch completes...",
        )

    shared_outputs = [
        image_base_out, image_detailed_out, status_output,
        history_state, history_gallery,
        latest_results_col, latest_results_state, latest_gallery,
        ksampler_seed_input, face_seed_input,
    ]

    batch_outputs = shared_outputs + [batch_url_output, batch_saved_paths_state]

    single_event = single_gen_btn.click(
        fn=generate_single,
        inputs=[
            single_prompt_input, server_addr_input, workflow_file_input, node_id_input,
            embedding_input, lora_input, lora_triggers_input,
            resize_checkbox, save_mode_radio, custom_filename_input,
            ksampler_seed_input, ksampler_seed_control,
            face_seed_input, face_seed_control,
            history_state,
        ],
        outputs=shared_outputs,
    )

    batch_event = batch_gen_btn.click(
        fn=generate_batch,
        inputs=[
            batch_prompt_input, server_addr_input, workflow_file_input, node_id_input,
            embedding_input, lora_input, lora_triggers_input,
            resize_checkbox, save_mode_radio, batch_prefix_input, custom_filename_input,
            ksampler_seed_input, ksampler_seed_control,
            face_seed_input, face_seed_control,
            character_name_input, base_url_input, batch_start_number_input,
            history_state,
        ],
        outputs=batch_outputs,
    )

    # New generations are inserted at the FRONT of the history, so every tile shifts by one (or more).
    # The stored selection index would then silently point at a different (older) entry, and the
    # inspector / re-run buttons would act on the wrong image. Clear the selection instead.
    def clear_selection_after_generation():
        return (
            None,                                   # selected_history_idx
            gr.update(selected_index=None),         # un-highlight the library tile
            None, "", "", ""                        # inspector image, file badge, title, prompt
        )

    selection_reset_outputs = [
        selected_history_idx, history_gallery,
        selected_full_image_view, selected_file_path_view,
        selected_title_view, selected_prompt_view
    ]
    single_event.then(fn=clear_selection_after_generation, inputs=None,
                      outputs=selection_reset_outputs, queue=False)
    batch_event.then(fn=clear_selection_after_generation, inputs=None,
                     outputs=selection_reset_outputs, queue=False)

    resume_event = batch_resume_btn.click(
        fn=resume_batch, inputs=[history_state], outputs=batch_outputs
    )
    resume_event.then(fn=clear_selection_after_generation, inputs=None,
                      outputs=selection_reset_outputs, queue=False)

    # --- Reload history from disk, like restarting the app ---
    def reload_history():
        history = load_history()
        # Empty the gallery first: it ignores a click on the tile it still thinks is selected.
        yield (gr.skip(), gr.update(value=[]), None, None, "", "", "", None)
        time.sleep(0.2)
        yield (
            history,
            gr.update(value=format_history_for_gallery(history), selected_index=None),
            None,                   # selected_history_idx
            None, "", "", "",       # inspector image, file badge, title, prompt
            None                    # inpaint editor
        )

    reload_outputs = [history_state, history_gallery] + [
        selected_history_idx, selected_full_image_view, selected_file_path_view,
        selected_title_view, selected_prompt_view, inpaint_editor
    ]
    history_reload_btn.click(fn=reload_history, inputs=None, outputs=reload_outputs)
    # Also on page load, so a browser refresh doesn't show the history from app start.
    demo.load(fn=reload_history, inputs=None, outputs=reload_outputs)

    # --- Day / batch actions ---
    def update_group_choices(history, current):
        choices = list(history_groups(history))
        return gr.update(choices=choices, value=current if current in choices else None)

    history_gallery.change(
        fn=update_group_choices, inputs=[history_state, group_dropdown], outputs=[group_dropdown], queue=False
    )
    # A different selection needs a new confirmation.
    group_dropdown.change(fn=lambda: False, inputs=None, outputs=[group_confirm], queue=False)
    group_replace_btn.click(
        fn=replace_in_group,
        inputs=[group_dropdown, group_find_input, group_replace_input, group_case, group_whole_word],
        outputs=[group_status],
        queue=False
    ).then(fn=reload_history, inputs=None, outputs=reload_outputs)

    group_rerun_event = group_rerun_btn.click(
        fn=rerun_group,
        inputs=[
            group_dropdown, group_confirm, group_versions, candidates_state, review_queue_state,
            server_addr_input, workflow_file_input, node_id_input,
            embedding_input, lora_input, lora_triggers_input,
            resize_checkbox, save_mode_radio,
        ],
        outputs=[
            image_base_out, image_detailed_out, status_output, history_state, history_gallery,
            selected_history_idx, selected_full_image_view, selected_file_path_view,
            selected_title_view, selected_prompt_view, inpaint_editor, group_confirm, review_queue_state,
            candidates_state, cand_gallery, cand_panel, cand_status,
            cand_existing_image, cand_preview_image, cand_selected_idx, cand_pick_info
        ]
    )

    candidate_outputs = [
        candidates_state, cand_gallery, cand_panel, cand_status,
        cand_existing_image, cand_preview_image, cand_selected_idx, cand_pick_info
    ]
    assert len(candidate_outputs) == CANDIDATE_UI_OUTPUT_COUNT

    rerun_outputs = [
        image_base_out, image_detailed_out, status_output,
        history_state, history_gallery,
        selected_history_idx, selected_title_view, selected_prompt_view,
        selected_full_image_view, selected_file_path_view
    ] + candidate_outputs

    rerun_same_event = rerun_same_btn.click(
        fn=rerun_generation_same_prompt,
        inputs=[
            selected_history_idx, history_state,
            server_addr_input, workflow_file_input, node_id_input,
            embedding_input, lora_input, lora_triggers_input,
            resize_checkbox, save_mode_radio,
            cand_count_slider, candidates_state
        ],
        outputs=rerun_outputs
    )

    rerun_diff_event = rerun_diff_btn.click(
        fn=rerun_generation_different_prompt,
        inputs=[
            selected_history_idx, history_state, selected_prompt_view,
            server_addr_input, workflow_file_input, node_id_input,
            embedding_input, lora_input, lora_triggers_input,
            resize_checkbox, save_mode_radio,
            cand_count_slider, candidates_state
        ],
        outputs=rerun_outputs
    )

    rerun_extra_lora_event = rerun_lora_btn.click(
        fn=rerun_generation_with_extra_lora,
        inputs=[
            selected_history_idx, history_state, selected_prompt_view,
            inspector_extra_lora, inspector_extra_triggers,
            server_addr_input, workflow_file_input, node_id_input,
            embedding_input, lora_input, lora_triggers_input,
            resize_checkbox, save_mode_radio,
            cand_count_slider, candidates_state
        ],
        outputs=rerun_outputs
    )

    # --- Candidate review events ---
    def update_candidate_hint(n):
        n = int(n or 1)
        if n <= 1:
            return "Classic mode: the re-run buttons replace the image immediately (previous version kept as `_old`)."
        return (f"Review mode: each re-run button will generate **{n} candidates** with the same settings. "
                "Your existing image stays untouched until you pick one.")

    cand_count_slider.change(
        fn=update_candidate_hint,
        inputs=[cand_count_slider],
        outputs=[cand_mode_hint],
        queue=False
    )

    cand_gallery.select(
        fn=on_candidate_selected,
        inputs=[candidates_state],
        outputs=[cand_preview_image, cand_selected_idx, cand_pick_info],
        queue=False
    )

    next_review = dict(
        fn=load_next_review,
        inputs=[candidates_state, review_queue_state, history_state],
        outputs=candidate_outputs + [review_queue_state],
    )

    use_event = cand_use_btn.click(
        fn=apply_selected_candidate,
        inputs=[cand_selected_idx, candidates_state, history_state],
        outputs=rerun_outputs
    )
    use_event.then(**next_review)
    use_event.then(
        # Refresh the inpaint editor so the next region edit starts from the updated image.
        fn=load_editor_from_state,
        inputs=[selected_history_idx, history_state],
        outputs=[inpaint_editor]
    )

    # --- Region inpaint events ---
    inpaint_event = inpaint_btn.click(
        fn=inpaint_region_candidates,
        inputs=[
            selected_history_idx, history_state, inpaint_editor, inpaint_prompt, selected_prompt_view,
            inpaint_denoise, inpaint_context, inpaint_grow, inpaint_feather, inpaint_use_bbox,
            inpaint_count,
            server_addr_input, workflow_file_input,
            embedding_input, lora_input, lora_triggers_input,
            inspector_extra_lora, inspector_extra_triggers,
            inpaint_mode, inpaint_remove_what,
            candidates_state
        ],
        outputs=rerun_outputs
    )

    inpaint_load_btn.click(
        fn=load_editor_from_state,
        inputs=[selected_history_idx, history_state],
        outputs=[inpaint_editor]
    )

    cand_zoom_btn.click(
        fn=None, inputs=None, outputs=None,
        _js="() => { if (window.openCandidateZoom) { window.openCandidateZoom(); } }"
    )

    cand_keep_btn.click(
        fn=keep_existing_discard_candidates,
        inputs=[candidates_state],
        outputs=[status_output] + candidate_outputs,
        queue=False
    ).then(**next_review)

    cand_discard_all_btn.click(
        fn=discard_review_queue,
        inputs=[candidates_state, review_queue_state],
        outputs=[status_output, review_queue_state] + candidate_outputs,
        queue=False
    )

    revert_btn.click(
        fn=revert_previous_image,
        inputs=[selected_history_idx, history_state],
        outputs=[
            image_base_out, image_detailed_out, status_output,
            history_state, history_gallery,
            selected_history_idx, selected_full_image_view, selected_file_path_view
        ]
    )

    # --- LoRA picker ---
    lora_rows = lora_names + lora_strengths
    lora_input.change(fn=rows_from_loras, inputs=[lora_input], outputs=lora_rows, queue=False)
    for widget in lora_names:
        widget.input(fn=loras_from_rows, inputs=[lora_input] + lora_rows, outputs=[lora_input], queue=False)
    for widget in lora_strengths:
        widget.release(fn=loras_from_rows, inputs=[lora_input] + lora_rows, outputs=[lora_input], queue=False)
    lora_list_outputs = lora_names + [grid_x_lora, grid_y_lora, lora_status]
    lora_refresh_btn.click(fn=refresh_lora_choices, inputs=[server_addr_input], outputs=lora_list_outputs, queue=False)
    demo.load(fn=refresh_lora_choices, inputs=[server_addr_input], outputs=lora_list_outputs, queue=False)

    # --- Comparison grid ---
    grid_event = grid_btn.click(
        fn=run_grid,
        inputs=[
            grid_prompt, grid_x_kind, grid_x_values, grid_x_lora, grid_y_kind, grid_y_values, grid_y_lora, grid_seed,
            server_addr_input, workflow_file_input, node_id_input, embedding_input, lora_input, lora_triggers_input,
        ],
        outputs=[grid_image, grid_file, grid_status]
    )

    stop_btn.click(
        fn=interrupt_comfy,
        inputs=[server_addr_input],
        outputs=[status_output],
        cancels=[single_event, batch_event, rerun_same_event, rerun_diff_event, rerun_extra_lora_event, inpaint_event, group_rerun_event, resume_event, grid_event],
        queue=False
    )

    # Stopping a group re-run still shows the versions that were finished.
    stop_btn.click(**next_review)

    # --- Comparing batch versions ---
    review_load_outputs = candidate_outputs + [review_queue_state, status_output]
    show_reviews_btn.click(fn=show_waiting_reviews, inputs=None, outputs=review_load_outputs, queue=False)
    for event in (batch_event, resume_event):
        event.then(fn=show_reviews_after_batch, inputs=[candidates_state], outputs=review_load_outputs, queue=False)

    # --- Seed & settings of the selected image ---
    def show_meta(idx, history):
        if idx is None or idx >= len(history):
            return ""
        return describe_meta(history[idx])

    meta_args = dict(fn=show_meta, inputs=[selected_history_idx, history_state],
                     outputs=[selected_meta_view], queue=False)
    selected_file_path_view.change(**meta_args)
    selected_prompt_view.change(**meta_args)
    history_gallery.change(**meta_args)

    def use_meta(idx, history):
        skip = [gr.skip()] * 11
        if idx is None or idx >= len(history):
            return skip + ["⚠️ Select an image from the History first."]
        entry = history[idx]
        meta = entry.get("meta")
        if not meta:
            return skip + ["⚠️ " + describe_meta(entry)]
        return [
            entry.get("prompt", ""), meta.get("ks_seed"), "fixed", meta.get("face_seed"), "fixed",
            meta.get("loras", ""), meta.get("triggers", ""), meta.get("embedding", ""),
            meta.get("negative", ""), meta.get("resize", True), meta.get("save_mode"),
            "✅ Loaded. Open Single Generation and click Generate. Seeds are now 'fixed'.",
        ]

    use_meta_btn.click(
        fn=use_meta, inputs=[selected_history_idx, history_state],
        outputs=[
            single_prompt_input, ksampler_seed_input, ksampler_seed_control,
            face_seed_input, face_seed_control, lora_input, lora_triggers_input,
            embedding_input, negative_input, resize_checkbox, save_mode_radio, status_output
        ]
    )

    # --- Remember settings between sessions ---
    settings_components = {
        "loras": lora_input, "triggers": lora_triggers_input, "embedding": embedding_input,
        "negative": negative_input, "resize": resize_checkbox, "save_mode": save_mode_radio,
        "batch_prefix": batch_prefix_input, "start_number": batch_start_number_input,
        "filename": custom_filename_input, "character": character_name_input,
        "base_url": base_url_input, "prompt_helper": enable_prompt_helper,
        "server": server_addr_input, "workflow": workflow_file_input, "node_id": node_id_input,
        "ks_seed": ksampler_seed_input, "ks_control": ksampler_seed_control,
        "face_seed": face_seed_input, "face_control": face_seed_control,
        "batch_versions": batch_versions_slider,
    }
    setting_keys = list(settings_components)
    setting_widgets = list(settings_components.values())

    def save_settings(*values):
        CURRENT_SETTINGS.update(zip(setting_keys, values))
        write_json(SETTINGS_FILE, CURRENT_SETTINGS)

    def restore_settings():
        return [CURRENT_SETTINGS[k] if CURRENT_SETTINGS.get(k) is not None else gr.skip() for k in setting_keys]

    demo.load(fn=restore_settings, inputs=None, outputs=setting_widgets, queue=False)
    for widget in setting_widgets:
        widget.change(fn=save_settings, inputs=setting_widgets, outputs=None, queue=False)

    # --- Backup & restore ---
    backup_btn.click(fn=create_backup, inputs=[backup_images_check], outputs=[backup_file, backup_status])
    restore_btn.click(
        fn=restore_backup, inputs=[restore_file], outputs=[backup_status]
    ).then(
        fn=restore_settings, inputs=None, outputs=setting_widgets
    ).then(fn=reload_history, inputs=None, outputs=reload_outputs)

    # Attach shortcuts properly on Gradio 3.x UI initialization
    demo.load(_js=SHORTCUT_JS)

if __name__ == "__main__":
    demo.queue(concurrency_count=10).launch(inbrowser=getattr(sys, "frozen", False))
