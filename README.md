# Nouveau website

Live site: https://experiencenouveau.com

Static one-page site for the Nouveau book club, hosted on Cloudflare Pages (project `experiencenouveau`), which deploys automatically on every push to `main`. The old Netlify site (nouveaubookclub.netlify.app) only redirects here via `netlify.toml`.

- `index.html`: the page (sign-up form posts to a Google Apps Script web app that writes to the "Nouveau Signups" Google Sheet)
- `baba-segi-cover.jpg`: current book-of-the-month cover
- `favicon.svg`: Nouveau book-spine symbol
- `google-apps-script.gs`: reference copy of the deployed Apps Script
