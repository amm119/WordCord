# WordCord

Turn Discord into a Microsoft Word document.

Messages live on a sheet of paper in the middle of a gray canvas, channels
become a Table of Contents on the left, and a full Word 2021 ribbon sits on
top — File, Home, Insert, Draw, Design, Layout, References, Mailings,
Review, View and Help.

## Features

- **Print Layout pagination** — the paper is split into separate Letter/A4
  pages with page breaks and page numbers, like a real document.
  Web Layout switches back to one continuous sheet.
- **Word 2021 ribbon** — Fluent-style icons, title bar with AutoSave and
  quick-access buttons, "Tell me what you want to do" search, status bar
  with word count and zoom slider.
- **Home** — font family/size, bold/italic/underline, text effects,
  highlight and font color (inserted as Discord ANSI colors), paragraph
  alignment, lists, and a Styles gallery that inserts Markdown.
- **Draw** — draw on the paper per channel, Ink to Shape, Replay,
  copy/download the drawing as PNG.
- **Design** — document themes, accent colors, fonts, watermark,
  page color and page borders.
- **References** — insert a Table of Contents of the server's channels,
  footnotes, citations (APA/MLA/Chicago/IEEE), captions, index.
- **Mailings** — mail-merge announcements with `{{name}}`, `{{greeting}}`
  and friends. Merged messages are inserted one at a time for you to
  send manually; nothing is auto-sent.
- **Dark Mode** — Word-style dark ribbon, canvas and page, with a
  Switch Modes button.
- **Disguise mode** — open a real `.docx`/`.doc`/`.txt` file and edit it
  under the same ribbon, toggled by a hotkey (default `Ctrl+Alt+W`).
- **Theme on/off** — one power button returns Discord to the default UI;
  a floating **W** button brings WordCord back.

## Install — full plugin (ribbon included)

WordCord is a Vencord **userplugin**, so it needs Vencord built from source:

```powershell
git clone https://github.com/Vendicated/Vencord
cd Vencord
pnpm install --frozen-lockfile
mkdir src\userplugins
# copy this repo's wordCord folder to src\userplugins\wordCord
pnpm build
pnpm inject   # first time only
```

Restart Discord, then enable **WordCord** in
**Settings → Vencord → Plugins**.

To update later: overwrite `src\userplugins\wordCord\index.ts` and
`style.css`, run `pnpm build`, press `Ctrl+R` in Discord.

## Install — theme only (no build)

`WordCord.theme.css` is the CSS-only edition: paper + Table of Contents,
no ribbon. Either drop it into your Vencord themes folder
(**Settings → Vencord → Themes → Open Themes Folder**) or add its raw URL
under **Settings → Vencord → Themes → Online Themes** so it updates itself.

## Notes

- Client modifications are against Discord's Terms of Service; use at your
  own risk.
- WordCord is a fan-made parody theme. It is not affiliated with, endorsed
  by, or sponsored by Microsoft or Discord Inc. Microsoft Word is a
  trademark of Microsoft Corporation.
- Development was AI-assisted; the code was reviewed and tested on a real
  Discord client before release.

## License

GPL-3.0, same as Vencord. See [LICENSE](LICENSE).
