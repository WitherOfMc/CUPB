# CUPB

Gradio front end for generating images with ComfyUI: single and batch generation, history, re-run candidates and region inpainting.

## Setup

1. With Python 3.11: `pip install -r requirements.txt`
2. Export your ComfyUI workflow in API format as `workflow_api.json` next to `app.py`.
3. Start ComfyUI (default `127.0.0.1:8188`), then run `python app.py`.

Batch image URLs need an image server base URL, set in Settings.

## Windows .exe

Each push to `main` builds `CUPB.exe`: open the **Actions** tab, pick the latest run and download **CUPB-windows**. Pushing a `v*` tag also creates a release with the exe.

Put the exe in its own folder together with your `workflow_api.json`, then run it. ComfyUI must already be running.
