# PDF to PowerPoint

Turns slide-deck PDFs back into editable PowerPoint files. Text becomes real text boxes, photos become movable pictures, and everything else becomes a background image.

## Download

Get the latest build from **Releases → latest**:

- **Windows:** `PDF-to-PowerPoint-Windows.zip`. Unzip it and run `PDF to PowerPoint.exe`. The first time, Windows SmartScreen may say "Windows protected your PC". Click **More info**, then **Run anyway**. The app isn't code-signed.
- **Mac (Apple silicon, M1 and later):** `PDF-to-PowerPoint-Mac-AppleSilicon.dmg`
- **Mac (Intel):** `PDF-to-PowerPoint-Mac-Intel.dmg`

  Open the .dmg and drag **PDF to PowerPoint** onto **Applications**. The app isn't signed by Apple, so the first time: open it, click **Done** on the warning, then go to **System Settings → Privacy & Security**, click **Open Anyway** and enter your password. After that it opens normally.

Nothing else needs installing.

## Command line

```
python pdf2pptx.py deck.pdf            # writes deck.pptx next to it
python pdf2pptx.py folder/ --dpi 300
```

## Building

Every push to `main` builds Windows and Mac apps with GitHub Actions and replaces the `latest` release.
