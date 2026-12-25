# Put the site online

Free, on GitHub Pages. You need git, a GitHub account and the [GitHub CLI](https://cli.github.com) (`gh auth login` once). In this folder:

```
git init -b main && git add . && git commit -m "Offbyrow"
gh repo create offbyrow --public --source . --push
gh api -X POST "repos/{owner}/{repo}/pages" -f build_type=workflow
gh workflow run website
```

The third line switches Pages on. The very first automatic run may fail because it started before that; the last line runs it again. After about a
minute the site is at `https://YOUR-NAME.github.io/offbyrow/`. Every later push to `main` tests and republishes it.

## Count visitors (do this before you share the link)

1. Create a free site at https://www.goatcounter.com and note its code.
2. Put the code in `web/config.js`, commit and push.

You then see page visits, where they came from, and two events: `file-checked` and `copy-saved`. No cookies, and nothing about any file. The footer
tells visitors that counting is on. `file-checked` is the number that matters. It counts checks, not people, so your own tests count too.

## Get into Google

1. Open https://search.google.com/search-console and add `https://YOUR-NAME.github.io/offbyrow/` as a "URL prefix" property.
2. Choose the "HTML tag" check, paste the tag into `index.html` next to `<!--head-->`, push, then press Verify.
3. Under Sitemaps, submit `sitemap.xml`.

## Other hosts

`node site/build.mjs --url https://your-address` and upload the `dist` folder. Leave out `--url` if you do not know the address yet.
