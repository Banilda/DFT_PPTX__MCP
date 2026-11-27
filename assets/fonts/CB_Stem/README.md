# CB Stem font package

The repository contains the supplied CB Stem desktop and web font files so a
fresh internal clone can reproduce PowerPoint typography and the HTML design
system.

- Desktop installation source: `CB_Stem.05ttf/`
- Alternative desktop format: `CB_Stem.05otf/`
- Browser assets: `CB_Stem.05web/`
- Installer: `scripts/install-cb-stem.ps1`

Run from the repository root:

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\install-cb-stem.ps1
```

Restart PowerPoint after installation.

## Distribution notice

No standalone font licence was present in the supplied archive. Keep these
files in an access-controlled internal repository until the organisation has
confirmed that its CB Stem licence permits redistribution to every repository
member. Do not publish this directory in a public repository without that
confirmation.
