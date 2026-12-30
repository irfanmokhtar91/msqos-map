# Field map

A phone map for field sites. `index.html` is the page (GitHub Pages). `apps-script/` is the backend, bound to a private Google Sheet.

- No site list, user names or keys are kept here. The page gets them from the backend after a valid key.
- The private seed file goes in `seed/`, which git ignores.
- After changing `apps-script/Code.gs`: paste it in the script editor, then Deploy > Manage deployments > Edit > New version. The URL stays the same.
- After changing the page files, raise the number in `CACHE` in `sw.js`.
