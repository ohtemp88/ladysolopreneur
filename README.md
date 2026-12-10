# ladysolopreneur.com

Static site for Lady Solopreneur, served by GitHub Pages (main branch, root folder). No build step.

- `/watch/` — private video screening. Viewers enter a 4-digit code; the page then loads the unlisted YouTube video and reports sign-ins and playback to a Google Sheet.
- `/apps-script/Code.gs` — the Google Apps Script web app behind `/watch/`. It holds no codes: codes, the off switch and the video ID live in the private "Video Viewing Log" sheet (tabs Viewers and Settings).

When the domain is bought: add a `CNAME` file containing `ladysolopreneur.com`, set the custom domain under Settings → Pages, and add the DNS records GitHub lists at the registrar.
