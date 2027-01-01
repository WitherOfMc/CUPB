## CUPB v1.1.0

### New
- **Date and time bars in the history:** each batch run has its own bar with its start time and image count. Other images are grouped per day.
- **Reload History button:** reloads the history from disk without restarting the app. Refreshing the browser page now does this too.

### Fixed
- In v1.0.0, actions that refresh the history library, such as re-running an image, failed with an error. This is fixed by updating Gradio to 3.50.2.

### Note
- Images generated before this version are grouped per day, because batch runs were not recorded.

### How to update
Download the new `CUPB.exe` below and replace the old one in the same folder. Your history and workflow stay where they are.
