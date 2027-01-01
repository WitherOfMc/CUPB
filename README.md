# CUPB

Gradio front end for generating images with ComfyUI: single and batch generation, history, re-run candidates and region inpainting.

## Setup

1. `pip install "gradio<4" websocket-client pillow numpy`
2. Export your ComfyUI workflow in API format as `workflow_api.json` next to `app.py`.
3. Start ComfyUI (default `127.0.0.1:8188`), then run `python app.py`.

Batch image URLs need an image server base URL, set in Settings.
