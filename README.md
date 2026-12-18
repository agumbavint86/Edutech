# Edutech
EduTech Creator Studio is a browser-based tool for turning a lesson script into a finished teaching video or slide deck. It is built with PHP and MySQL on the server and plain JavaScript in the browser.
# EduTech Creator Studio

Turn a lesson script into slides, narrated video, PowerPoint and YouTube assets, right in the browser.

## Features
- Script planner with word-count timing and a pacing highlighter
- Slide editor: click any text on the slide to type in it; add, move, resize, rotate and recolour shapes, text boxes and pictures
- Expandable editor with a Word-style ribbon (Home, Insert, Format, Design). Press `Ctrl+E` or use the Expand button
- Imports PDF, PowerPoint (.pptx) and Markdown. Long text is split automatically so it fits each slide
- Exports MP4 video, editable PPTX, Markdown, SRT captions, PNG thumbnail and a YouTube pack
- Presentation mode with teleprompter and live narration recording

## Run it
You need any PHP 8+ host (shared hosting, XAMPP, or `php -S localhost:8000`). **No database is required.**

1. Upload `index.php` and `api.php` to a folder on the host.
2. Make sure PHP can write to that folder. It creates a `data/` folder on first use for projects and uploads (blocked from the web by `.htaccess`).
3. Open `index.php`.

Optional settings: copy `config.example.php` to `config.local.php`.

## Editing shortcuts
| Action | Shortcut |
|---|---|
| Expand / collapse editor | Ctrl+E |
| Nudge selected object | Arrow keys (Shift = bigger step) |
| Duplicate / delete object | Ctrl+D / Delete |
| Deselect / leave expanded view | Esc |
| Rotate in 15° steps | Hold Shift while rotating |
| Turn off snapping while dragging | Hold Alt |
