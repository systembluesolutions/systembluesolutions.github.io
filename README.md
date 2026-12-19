# System Blue Solutions · Check-In

A browser-based selfie check-in page for System Blue Solutions staff:
Shift In, Start/End Break and Shift Out, each with a photo, time and location.

## Use it
Open the GitHub Pages link for this repository, enter your name and employee ID, then click **Shift In**.
Allow camera and location access when your browser asks.

## Current limits (prototype)
- Logs and photos are saved **only in the browser on that device**. Managers can't see them yet.
- Schedule (8:00 AM – 5:00 PM, lunch 12:00) is the same for everyone; edit `SHIFT` in `index.html`.
- Saving is simulated in `confirmLog()` in `index.html`. Connect a real backend there to store logs centrally.

## Hosting
Served by GitHub Pages from the `main` branch root (`index.html`).
