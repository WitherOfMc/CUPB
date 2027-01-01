## CUPB v1.0.0

First release.

### New
- **Replace a word in batch prompts:** swap a word (for example `table` to `chair`) across all prompts before running. Whole-word matching is on by default, with optional case sensitivity.
- **Windows .exe:** no Python installation needed.

### Included
- Single and batch generation through ComfyUI
- History library with re-run, multiple candidates and revert
- Region inpainting
- Batch zip export and image URL list

### Privacy
- Gradio usage statistics are turned off by default.
- History and generated images are stored on your computer.

### How to run
1. Download `CUPB.exe` below and put it in its own folder.
2. Add your ComfyUI workflow, exported in API format, as `workflow_api.json`.
3. Start ComfyUI, then run `CUPB.exe`.

The exe is not code-signed, so Windows may show a warning on first launch.
