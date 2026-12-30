/*
 * WordCord — a Vencord userplugin that turns Discord into Microsoft Word.
 *
 * Layout mapping:
 *   server rail        -> document thumbnails (square icons, Word blue rail)
 *   channel sidebar    -> Navigation Pane / Table of Contents
 *                          (categories = Heading 1, channels = TOC entries
 *                           with dotted leaders + page numbers)
 *   message list       -> the main paper (centered A4 sheet on a gray canvas)
 *   member list        -> Comments / Review pane
 *   message input      -> footer of the sheet
 *   injected ribbon    -> File / Home / Insert / Draw / Design / Layout /
 *                          Review / View tabs (Draw = pen over the paper,
 *                          Design = themes / watermark / page borders)
 *                          with working formatting buttons (Discord markdown)
 *   injected statusbar -> page, word count, language, zoom slider
 *
 * Install: copy this whole `wordCord` folder into `Vencord/src/userplugins/`,
 * then `pnpm build` (+ `pnpm inject` once), restart Discord and enable
 * "WordCord" in Settings -> Vencord -> Plugins.
 */

import { definePluginSettings } from "@api/Settings";
import definePlugin, { OptionType } from "@utils/types";
import { strFromU8, unzipSync } from "fflate";

import managedStyle from "./style.css?managed";

/* ------------------------------------------------------------------ */
/* Settings                                                            */
/* ------------------------------------------------------------------ */

const settings = definePluginSettings({
    themeEnabled: {
        type: OptionType.BOOLEAN,
        description: "WordCord theme on/off (off = default Discord/Vencord UI, floating W button brings it back)",
        default: true,
        onChange: () => applySettings()
    },
    pageLayout: {
        type: OptionType.BOOLEAN,
        description: "Print Layout: split the paper into separate pages with page breaks (off = Web Layout, one continuous sheet)",
        default: true,
        onChange: () => applySettings()
    },
    showRibbon: {
        type: OptionType.BOOLEAN,
        description: "Show the Word ribbon (File / Home / Insert / Draw / Design / Layout / References / Mailings / Review / View / Help) on top",
        default: true,
        onChange: () => applySettings()
    },
    showStatusBar: {
        type: OptionType.BOOLEAN,
        description: "Show the Word status bar (page, word count, zoom) at the bottom",
        default: true,
        onChange: () => applySettings()
    },
    hideMemberList: {
        type: OptionType.BOOLEAN,
        description: "Hide the member list (the Comments pane) for a clean sheet of paper",
        default: false,
        onChange: () => applySettings()
    },
    hideAvatars: {
        type: OptionType.BOOLEAN,
        description: "Hide avatars so messages read like plain paragraphs",
        default: false,
        onChange: () => applySettings()
    },
    serifBody: {
        type: OptionType.BOOLEAN,
        description: "Use a serif body font (Cambria) instead of Calibri",
        default: false,
        onChange: () => applySettings()
    },
    paperSize: {
        type: OptionType.SELECT,
        description: "Paper size of the message sheet",
        options: [
            { label: "A4 (794px)", value: "794px" },
            { label: "Letter (816px)", value: "816px", default: true },
            { label: "Wide (1000px)", value: "1000px" },
            { label: "Narrow (680px)", value: "680px" }
        ],
        onChange: () => applySettings()
    },
    showChannelIcons: {
        type: OptionType.BOOLEAN,
        description: "Show channel icons in the Table of Contents (off = plain text only)",
        default: true,
        onChange: () => applySettings()
    },
    showRoleColors: {
        type: OptionType.BOOLEAN,
        description: "Show role colors on usernames in chat and the member list",
        default: true,
        onChange: () => applySettings()
    },
    showProfileTags: {
        type: OptionType.BOOLEAN,
        description: "Show profile tags and badges (bot tags, clan tags, badges) in chat and profiles",
        default: true,
        onChange: () => applySettings()
    },
    darkMode: {
        type: OptionType.BOOLEAN,
        description: "Word Dark Mode: dark ribbon, title bar, canvas and panes",
        default: false,
        onChange: () => applySettings()
    },
    darkPage: {
        type: OptionType.BOOLEAN,
        description: "In Dark Mode, also make the page itself dark (Word's Switch Modes)",
        default: true,
        onChange: () => applySettings()
    },
    disguiseHotkey: {
        type: OptionType.STRING,
        description: "Hotkey to toggle between the Word disguise and Discord (e.g. Ctrl+Alt+W)",
        default: "Ctrl+Alt+W",
        placeholder: "Ctrl+Alt+W"
    }
});

/* ------------------------------------------------------------------ */
/* Small DOM helpers                                                   */
/* ------------------------------------------------------------------ */

type El = HTMLElement;

function el(tag: string, className = "", text = ""): El {
    const node = document.createElement(tag);
    if (className) node.className = className;
    if (text) node.textContent = text;
    return node;
}

/*
 * Word 2021-style ribbon icons: inline SVG (Fluent-like line icons with
 * Word accent colors), drawn locally so no external assets are needed.
 */
const ICON_PATHS: Record<string, string> = {
    paste: '<rect x="6" y="4" width="12" height="17" rx="1" fill="#fff"/><rect x="9" y="2.5" width="6" height="3.5" rx="1" fill="#f2c94c"/><path d="M9 10h6M9 13.5h6M9 17h4"/>',
    copy: '<rect x="8" y="8" width="12" height="13" rx="1" fill="#fff"/><path d="M16 8V5a1 1 0 0 0-1-1H5a1 1 0 0 0-1 1v10a1 1 0 0 0 1 1h3"/>',
    cut: '<circle cx="6" cy="7" r="2.6"/><circle cx="6" cy="17" r="2.6"/><path d="M8.2 8.8 20 19M8.2 15.2 20 5"/>',
    painter: '<path d="M15 3l6 6-7.5 7.5H8V11z" fill="#f7d774"/><path d="M8 11l-3.5 8L8 16.5M13 5l6 6"/>',
    find: '<circle cx="10.5" cy="10.5" r="6.5" fill="#e8eff7"/><path d="M15.5 15.5 21 21"/>',
    replace: '<path d="M4 8h13M14 4.5 17.5 8 14 11.5M20 16H7M10 12.5 6.5 16l3.5 3.5"/>',
    select: '<rect x="3" y="3" width="13" height="13" stroke-dasharray="3 2.4"/><path d="M13 13l7 3-3 .8L15.8 20z" fill="#262626"/>',
    table: '<rect x="3" y="4" width="18" height="16"/><path d="M3 9.3h18M3 14.6h18M9 4v16M15 4v16"/><path d="M3 4h18v5.3H3z" fill="#b7d7f2" stroke="none"/>',
    picture: '<rect x="3" y="4" width="18" height="16" fill="#e8eff7"/><circle cx="8.5" cy="9" r="1.8" fill="#f2c94c" stroke="none"/><path d="M4 19l5-6 4 4 3-3 4 5"/>',
    shapes: '<rect x="3" y="9" width="11" height="11" fill="#b7d7f2"/><circle cx="15.5" cy="9.5" r="6" fill="#f7d774" fill-opacity=".75"/>',
    star: '<path d="M12 3l2.7 5.6 6.1.8-4.5 4.2 1.1 6-5.4-3-5.4 3 1.1-6L3.2 9.4l6.1-.8z" fill="#f2c94c"/>',
    chart: '<path d="M4 4v16h17"/><rect x="7" y="12" width="3" height="7" fill="#2b579a" stroke="none"/><rect x="12" y="8" width="3" height="11" fill="#ed7d31" stroke="none"/><rect x="17" y="5" width="3" height="14" fill="#548235" stroke="none"/>',
    smartart: '<circle cx="12" cy="5" r="3" fill="#b7d7f2"/><circle cx="5" cy="18" r="3" fill="#f7d774"/><circle cx="19" cy="18" r="3" fill="#c6e0b4"/><path d="M10.5 7.5 6.5 15M13.5 7.5l4 7.5M8 18h8"/>',
    link: '<path d="M10 14a4.5 4.5 0 0 0 6.4 0l3-3a4.5 4.5 0 1 0-6.4-6.4l-1.5 1.5M14 10a4.5 4.5 0 0 0-6.4 0l-3 3a4.5 4.5 0 1 0 6.4 6.4l1.5-1.5"/>',
    bookmark: '<path d="M7 3h10v18l-5-4-5 4z" fill="#f7d774"/>',
    comment: '<path d="M4 4h16v12H9l-5 4z" fill="#fff"/><path d="M8 8.5h8M8 12h5"/>',
    header: '<rect x="6" y="3" width="12" height="18" fill="#fff"/><path d="M6 3h12v4H6z" fill="#2b579a" stroke="none"/><path d="M9 12h6M9 15.5h6"/>',
    footer: '<rect x="6" y="3" width="12" height="18" fill="#fff"/><path d="M6 17h12v4H6z" fill="#2b579a" stroke="none"/><path d="M9 8h6M9 11.5h6"/>',
    pageNumber: '<rect x="6" y="3" width="12" height="18" fill="#fff"/><path d="M10 8l-1 8M15 8l-1 8M8.5 11h7M8 14.5h7"/>',
    textbox: '<rect x="3" y="5" width="18" height="14"/><path d="M9.5 16 12 9l2.5 7M10.4 13.8h3.2"/>',
    quickparts: '<rect x="4" y="4" width="7" height="7" fill="#b7d7f2"/><rect x="13" y="4" width="7" height="7"/><rect x="4" y="13" width="7" height="7"/><rect x="13" y="13" width="7" height="7" fill="#f7d774"/>',
    wordart: '<path d="M5 19 10 5h3l5 14M7.2 14h8.6" stroke="#2b579a" stroke-width="2.4"/>',
    dropcap: '<path d="M4 19V6l4-1 4 14M5.8 14h4.4" stroke-width="2"/><path d="M15 8h6M15 12h6M15 16h4"/>',
    signature: '<path d="M4 18c4-8 6-10 7-6 .8 3 3-4 5-4 1.5 0 0 5 4 6"/><path d="M3 21h18"/>',
    object: '<path d="M12 3l8 4.5v9L12 21l-8-4.5v-9z" fill="#e8eff7"/><path d="M4 7.5 12 12l8-4.5M12 12v9"/>',
    equation: '<path d="M5 6h14M8 6v12M16 6v12M6 18h12" stroke-width="2"/>',
    symbol: '<path d="M7 5a7 7 0 1 0 10 0M7 5l-1 6h5M17 5l1 6h-5" stroke-width="1.9"/>',
    pen: '<path d="M4 20l1-4L16.5 4.5a2.1 2.1 0 0 1 3 3L8 19z" fill="#b7d7f2"/><path d="M14.5 6.5l3 3"/>',
    pencil: '<path d="M4 20l1-4L16.5 4.5a2.1 2.1 0 0 1 3 3L8 19z" fill="#f7d774"/><path d="M14.5 6.5l3 3M4 20l4-1-3-3z" fill="#262626"/>',
    highlighter: '<path d="M5 15 14 4l6 6-9 9H5z" fill="#fff2cc"/><path d="M3 21h18" stroke="#f2c94c" stroke-width="3"/>',
    eraser: '<path d="M7 20l-3-3L15 6l5 5-8 9z" fill="#f6d7e2"/><path d="M9 20h11"/>',
    undo: '<path d="M8 6 4 10l4 4M4 10h9a6 6 0 0 1 0 12h-3"/>',
    redo: '<path d="M16 6l4 4-4 4M20 10h-9a6 6 0 0 0 0 12h3"/>',
    save: '<path d="M5 3h12l4 4v14H5z" fill="#e8eff7"/><path d="M8 3v5h8V3M8 21v-7h8v7"/>',
    print: '<path d="M7 8V3h10v5"/><rect x="4" y="8" width="16" height="8" rx="1.5" fill="#e8eff7"/><path d="M7 13h10v8H7z" fill="#fff"/>',
    share: '<circle cx="6" cy="12" r="2.6" fill="#b7d7f2"/><circle cx="17" cy="5.5" r="2.6" fill="#f7d774"/><circle cx="17" cy="18.5" r="2.6" fill="#c6e0b4"/><path d="M8.4 10.8 14.6 7M8.4 13.2l6.2 3.8"/>',
    folder: '<path d="M3 7a2 2 0 0 1 2-2h4l2 2.5h8A2 2 0 0 1 21 9.5V18a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z" fill="#f7d774"/>',
    keyboard: '<rect x="2.5" y="6" width="19" height="12" rx="2"/><path d="M6 10h.1M10 10h.1M14 10h.1M18 10h.1M7 14.5h10"/>',
    trash: '<path d="M4 7h16M9 7V4h6v3M6.5 7l1 13h9l1-13M10 11v6M14 11v6"/>',
    count: '<path d="M9 4 7.5 20M16.5 4 15 20M4.5 9h16M4 15h16"/>',
    spelling: '<path d="M5 19 10 5h3l5 14M7.2 14h8.6"/><path d="M15.5 17.5l2 2 3.5-4" stroke="#548235" stroke-width="2"/>',
    book: '<path d="M12 6c-2-1.6-5-2-8-2v14c3 0 6 .4 8 2 2-1.6 5-2 8-2V4c-3 0-6 .4-8 2z" fill="#fff"/><path d="M12 6v14"/>',
    speaker: '<path d="M4 10v4h3.5L12 18V6l-4.5 4z" fill="#b7d7f2"/><path d="M15.5 9.5a4 4 0 0 1 0 5M18 7a7.5 7.5 0 0 1 0 10"/>',
    accessibility: '<circle cx="12" cy="5" r="2.2" fill="#2b579a" stroke="none"/><path d="M5 9.5c4.5 1 9.5 1 14 0M12 10v5M12 15l-3.5 6M12 15l3.5 6"/>',
    check: '<path d="M4.5 12.5 10 18 19.5 6" stroke="#548235" stroke-width="2.4"/>',
    cross: '<path d="M6 6l12 12M18 6 6 18" stroke="#c00000" stroke-width="2.2"/>',
    globe: '<circle cx="12" cy="12" r="9" fill="#e8eff7"/><path d="M3 12h18M12 3c2.8 2.6 4 5.6 4 9s-1.2 6.4-4 9c-2.8-2.6-4-5.6-4-9s1.2-6.4 4-9z"/>',
    lock: '<rect x="5" y="10" width="14" height="10" rx="1.5" fill="#f7d774"/><path d="M8.5 10V7.5a3.5 3.5 0 0 1 7 0V10"/><circle cx="12" cy="15" r="1.6" fill="#262626" stroke="none"/>',
    flag: '<path d="M6 21V4"/><path d="M6 4.5c4-2 7 2 12 0v8c-5 2-8-2-12 0" fill="#f6d7e2"/>',
    read: '<path d="M12 6c-2-1.6-5-2-8-2v14c3 0 6 .4 8 2 2-1.6 5-2 8-2V4c-3 0-6 .4-8 2z" fill="#e8eff7"/><path d="M12 6v14M7 8.5c1.5 0 2.6.2 3.5.7M13.5 9.2c.9-.5 2-.7 3.5-.7"/>',
    outline: '<path d="M9 6h11M9 12h11M9 18h11"/><circle cx="4.8" cy="6" r="1.3" fill="#2b579a" stroke="none"/><circle cx="4.8" cy="12" r="1.3" fill="#2b579a" stroke="none"/><circle cx="4.8" cy="18" r="1.3" fill="#2b579a" stroke="none"/>',
    draft: '<rect x="6" y="3" width="12" height="18" fill="#fff"/><path d="M9 8h6M9 11.5h6M9 15h3.5"/><path d="M15.5 17.5 20 13l1.8 1.8-4.5 4.5-2.3.5z" fill="#f7d774"/>',
    monitor: '<rect x="3" y="4" width="18" height="13" rx="1.5" fill="#e8eff7"/><path d="M9 21h6M12 17v4"/>',
    ruler: '<rect x="2.5" y="9" width="19" height="6.5" transform="rotate(-12 12 12)" fill="#f7d774"/><path d="M7 10.2l.7 2.4M11 9.3l.7 2.4M15 8.4l.7 2.4"/>',
    statusbar: '<rect x="3" y="5" width="18" height="14"/><path d="M3 15.5h18v3.5H3z" fill="#2b579a" stroke="none"/>',
    grid: '<rect x="4" y="4" width="16" height="16"/><path d="M4 9.3h16M4 14.6h16M9.3 4v16M14.6 4v16"/>',
    tag: '<path d="M4 4h8l8 8-8 8-8-8z" fill="#f7d774"/><circle cx="8" cy="8" r="1.6" fill="#fff"/>',
    palette: '<path d="M12 3a9 9 0 1 0 0 18c1.8 0 2-1.4 1.2-2.4-.9-1.1.1-2.6 1.8-2.6H18a3.5 3.5 0 0 0 3.5-3.5C21.5 7 17.2 3 12 3z" fill="#fff"/><circle cx="7.5" cy="10" r="1.5" fill="#c00000" stroke="none"/><circle cx="12" cy="7" r="1.5" fill="#f2c94c" stroke="none"/><circle cx="16.5" cy="10" r="1.5" fill="#2b579a" stroke="none"/>',
    page: '<path d="M7 3h8l4 4v14H7z" fill="#fff"/><path d="M15 3v4h4M10 12h6M10 15.5h6"/>',
    pages: '<path d="M8 5h9l3 3v13H8z" fill="#fff"/><path d="M16 5V3H6a1 1 0 0 0-1 1v13"/>',
    window: '<rect x="4" y="4" width="16" height="16" rx="1.5"/><path d="M4 8.5h16"/><circle cx="6.8" cy="6.2" r=".9" fill="#c00000" stroke="none"/><circle cx="10" cy="6.2" r=".9" fill="#f2c94c" stroke="none"/>',
    focus: '<circle cx="12" cy="12" r="8.5"/><circle cx="12" cy="12" r="4.5"/><circle cx="12" cy="12" r="1.4" fill="#c00000" stroke="none"/>',
    fullscreen: '<path d="M4 9V4h5M20 9V4h-5M4 15v5h5M20 15v5h-5"/>',
    split: '<rect x="3" y="5" width="18" height="14"/><path d="M12 5v14"/>',
    switch: '<path d="M7 4 3.5 7.5 7 11M3.5 7.5H17M17 13l3.5 3.5L17 20M20.5 16.5H7"/>',
    avatar: '<circle cx="12" cy="8" r="4" fill="#b7d7f2"/><path d="M4.5 20.5c1.4-3.6 4.2-5 7.5-5s6.1 1.4 7.5 5"/>',
    font: '<path d="M5 19 10 5h3l5 14M7.2 14h8.6" stroke-width="1.9"/>',
    theme: '<rect x="3" y="4" width="18" height="16" fill="#fff"/><path d="M3 4h18v5H3z" fill="#2b579a" stroke="none"/><path d="M6 13h7M6 16.5h10" stroke="#ed7d31"/>',
    watermark: '<rect x="6" y="3" width="12" height="18" fill="#fff"/><path d="M8.5 16 12 8l3.5 8M9.8 13.5h4.4" stroke="#b7d7f2" stroke-width="2"/>',
    margins: '<rect x="5" y="3" width="14" height="18" fill="#fff"/><rect x="8.5" y="6.5" width="7" height="11" stroke-dasharray="2.4 2"/>',
    orientation: '<rect x="4" y="7" width="16" height="11" fill="#fff"/><path d="M17 3.5a8 8 0 0 1 3.5 3M20.5 3v3.8H16.7"/>',
    size: '<rect x="7" y="3" width="11" height="18" fill="#fff"/><path d="M4 7v10M2.8 9.5 4 7l1.2 2.5M2.8 14.5 4 17l1.2-2.5"/>',
    columns: '<rect x="4" y="4" width="16" height="16"/><path d="M9.3 4v16M14.6 4v16"/><path d="M4 4h5.3v16H4z" fill="#b7d7f2" stroke="none"/>',
    breaks: '<rect x="6" y="3" width="12" height="18" fill="#fff"/><path d="M4 12h16" stroke-dasharray="3 2.4" stroke="#c00000"/>',
    lineNumbers: '<path d="M10 6h10M10 12h10M10 18h10"/><path d="M4 5.2 5.6 4v4M3.8 11.2h2.4l-2.4 2.4h2.6M3.8 17h2.6l-1.2 1.4 1.2 1.6H3.8"/>',
    hyphenation: '<path d="M4 7h9M4 12h6M4 17h9"/><path d="M16.5 12h4.5" stroke="#c00000" stroke-width="2.2"/>',
    indent: '<path d="M11 6h9M11 12h9M11 18h9"/><path d="M4 9.5 7.5 12 4 14.5z" fill="#2b579a" stroke="none"/>',
    outdent: '<path d="M11 6h9M11 12h9M11 18h9"/><path d="M7.5 9.5 4 12l3.5 2.5z" fill="#2b579a" stroke="none"/>',
    spacing: '<path d="M7 5h13M7 12h13M7 19h13"/><path d="M3.5 8.5 5 6l1.5 2.5M3.5 15.5 5 18l1.5-2.5"/>',
    position: '<rect x="4" y="4" width="16" height="16"/><rect x="13" y="4" width="7" height="7" fill="#f7d774"/>',
    wrap: '<rect x="8" y="8" width="8" height="8" fill="#b7d7f2"/><path d="M3 6h18M3 18h18M3 12h3M18 12h3"/>',
    bring: '<rect x="8" y="8" width="12" height="12" fill="#f7d774"/><path d="M16 8V5a1 1 0 0 0-1-1H5a1 1 0 0 0-1 1v10a1 1 0 0 0 1 1h3"/>',
    send: '<rect x="4" y="4" width="12" height="12" fill="#b7d7f2"/><path d="M16 12h3a1 1 0 0 1 1 1v6a1 1 0 0 1-1 1h-6a1 1 0 0 1-1-1v-3"/>',
    selectionPane: '<rect x="4" y="3" width="16" height="18"/><path d="M8 8h8M8 12h8M8 16h5"/><path d="m15.5 15.5 1.8 1.8 3-3.4" stroke="#548235"/>',
    alignLeft: '<path d="M4 6h16M4 10h10M4 14h16M4 18h10"/>',
    alignCenter: '<path d="M4 6h16M7 10h10M4 14h16M7 18h10"/>',
    alignRight: '<path d="M4 6h16M10 10h10M4 14h16M10 18h10"/>',
    alignJustify: '<path d="M4 6h16M4 10h16M4 14h16M4 18h16"/>',
    group: '<rect x="3" y="3" width="18" height="18" stroke-dasharray="3 2.4"/><rect x="7" y="7" width="6" height="6" fill="#b7d7f2"/><circle cx="16" cy="16" r="3.4" fill="#f7d774"/>',
    rotate: '<path d="M20 12a8 8 0 1 1-2.3-5.6M20 3v4.5h-4.5"/>',
    bullets: '<path d="M10 6h10M10 12h10M10 18h10"/><circle cx="5" cy="6" r="1.5" fill="#262626" stroke="none"/><circle cx="5" cy="12" r="1.5" fill="#262626" stroke="none"/><circle cx="5" cy="18" r="1.5" fill="#262626" stroke="none"/>',
    numbering: '<path d="M11 6h9M11 12h9M11 18h9"/><path d="M4.5 5 6 4v4M4 10.5h2.6L4 13h2.8M4 16.5h2.8L5.4 18l1.4 1.8H4"/>',
    multilevel: '<path d="M13 5h7M13 10h7M13 15h7M13 20h7M8 7.5h12M8 17.5h12"/><circle cx="4.5" cy="5" r="1.2" fill="#262626" stroke="none"/><circle cx="4.5" cy="15" r="1.2" fill="#262626" stroke="none"/>',
    sort: '<path d="M7 4v13M4.5 14.5 7 17l2.5-2.5M17 20V7M14.5 9.5 17 7l2.5 2.5"/><path d="M11 6h4M11 10h3M11 14h2"/>',
    pilcrow: '<path d="M9 4v16M15 4v16M15 4H9.5a4 4 0 1 0 0 8H15"/>',
    shading: '<rect x="4" y="5" width="16" height="14" fill="#d9d9d9"/><path d="M7 10h10M7 14h7"/>',
    borders: '<rect x="4" y="4" width="16" height="16" stroke-width="2"/><path d="M4 12h16"/>',
    clearFormat: '<path d="M5 19 10 5h3l5 14M7.2 14h8.6"/><path d="M15 15l6 6M21 15l-6 6" stroke="#c00000" stroke-width="2"/>',
    effects: '<path d="M5 19 10 5h3l5 14M7.2 14h8.6" stroke="#7030a0" stroke-width="2"/><path d="M17.5 4l.8 2 2 .8-2 .8-.8 2-.8-2-2-.8 2-.8z" fill="#f2c94c" stroke="none"/>',
    envelope: '<rect x="3" y="6" width="18" height="13" fill="#fff"/><path d="M3.5 7 12 13.5 20.5 7"/>',
    labels: '<rect x="3" y="4" width="8" height="7" fill="#b7d7f2"/><rect x="13" y="4" width="8" height="7"/><rect x="3" y="13" width="8" height="7"/><rect x="13" y="13" width="8" height="7" fill="#f7d774"/>',
    people: '<circle cx="9" cy="8.5" r="3.4" fill="#b7d7f2"/><path d="M3 20c.9-3.2 3-4.6 6-4.6s5.1 1.4 6 4.6"/><circle cx="17" cy="9.5" r="2.7" fill="#f7d774"/><path d="M16.5 15.6c2.4.2 3.9 1.5 4.5 4"/>',
    greeting: '<path d="M4 5h16v11H9l-5 4z" fill="#fff"/><path d="M8 9.5h8M8 12.8h5"/>',
    mergeField: '<path d="M8 4H6a2 2 0 0 0-2 2v3a3 3 0 0 1-2 3 3 3 0 0 1 2 3v3a2 2 0 0 0 2 2h2M16 4h2a2 2 0 0 1 2 2v3a3 3 0 0 0 2 3 3 3 0 0 0-2 3v3a2 2 0 0 1-2 2h-2"/>',
    preview: '<path d="M2.5 12S6 5.5 12 5.5 21.5 12 21.5 12 18 18.5 12 18.5 2.5 12 2.5 12z" fill="#e8eff7"/><circle cx="12" cy="12" r="3.2" fill="#2b579a" stroke="none"/>',
    footnote: '<rect x="6" y="3" width="12" height="18" fill="#fff"/><path d="M9 7h6M9 10.5h6"/><path d="M9 17.5h6" stroke="#c00000"/><path d="M9 14.8h.1" stroke-width="2.6"/>',
    citation: '<path d="M6 4h13v16H6z" fill="#fff"/><path d="M6 4v16M9.5 8h6M9.5 11.5h6"/><path d="M9.5 15.5h3" stroke="#ed7d31"/>',
    caption: '<rect x="3" y="4" width="18" height="12" fill="#e8eff7"/><circle cx="8.5" cy="8.5" r="1.6" fill="#f2c94c" stroke="none"/><path d="M4 15l5-5 4 4 3-3 4 4M7 20h10"/>',
    index: '<path d="M9 5h11M9 9.5h11M9 14h11M9 18.5h11"/><path d="M4 5h2M4 9.5h2M4 14h2M4 18.5h2" stroke="#2b579a" stroke-width="2.2"/>',
    toc: '<path d="M4 5h16M7 9.5h13M7 14h13M4 18.5h16"/><path d="M4 9.5h.1M4 14h.1" stroke-width="2.6"/>',
    macros: '<rect x="4" y="4" width="16" height="16" rx="1.5"/><path d="M9 9l-2.5 3L9 15M15 9l2.5 3L15 15" stroke="#c00000"/>',
    properties: '<path d="M5 7h14M5 12h14M5 17h14"/><circle cx="9" cy="7" r="2" fill="#fff"/><circle cx="15" cy="12" r="2" fill="#fff"/><circle cx="8" cy="17" r="2" fill="#fff"/>',
    checkbox: '<rect x="4" y="4" width="16" height="16" rx="2" fill="#fff"/><path d="m8 12.5 2.8 2.8L16.5 9" stroke="#2b579a" stroke-width="2.2"/>',
    calendar: '<rect x="4" y="5" width="16" height="16" rx="1.5" fill="#fff"/><path d="M4 10h16M8 3v4M16 3v4"/><path d="M4 5h16v5H4z" fill="#c00000" stroke="none"/>',
    code: '<path d="M9 8l-4.5 4L9 16M15 8l4.5 4L15 16" stroke-width="2"/>',
    emoji: '<circle cx="12" cy="12" r="9" fill="#fff2cc"/><circle cx="8.8" cy="10" r="1.2" fill="#262626" stroke="none"/><circle cx="15.2" cy="10" r="1.2" fill="#262626" stroke="none"/><path d="M7.5 14.5c1.2 1.8 2.8 2.6 4.5 2.6s3.3-.8 4.5-2.6"/>',
    download: '<path d="M12 4v11M7 11l5 5 5-5M4.5 20h15"/>',
    upload: '<path d="M12 15V4M7 8l5-5 5 5M4.5 20h15"/>',
    idea: '<path d="M9.5 18h5M10.5 21h3"/><path d="M12 3a6.5 6.5 0 0 1 3.6 11.9c-.7.5-1.1 1.2-1.3 2.1h-4.6c-.2-.9-.6-1.6-1.3-2.1A6.5 6.5 0 0 1 12 3z" fill="#fff2cc"/>',
    lasso: '<path d="M12 4a8 6.5 0 1 0 8 6.5" stroke-dasharray="3 2.4"/><path d="M20 10.5c1.8 2.8 1 5.5-1.5 6.5L15 20l1-4.5"/>',
    doc: '<path d="M7 3h8l4 4v14H7z" fill="#fff"/><path d="M15 3v4h4M10 12h6M10 15.5h6"/>',
    help: '<circle cx="12" cy="12" r="9" fill="#e8eff7"/><path d="M9.5 9.3A2.7 2.7 0 1 1 12 12.2V14" stroke="#2b579a" stroke-width="2"/><path d="M12 17.2h.1" stroke="#2b579a" stroke-width="2.8"/>',
    support: '<path d="M4.5 13a7.5 7.5 0 0 1 15 0"/><rect x="3" y="12.5" width="4" height="6.5" rx="1.6" fill="#b7d7f2"/><rect x="17" y="12.5" width="4" height="6.5" rx="1.6" fill="#b7d7f2"/><path d="M19 19a4 4 0 0 1-4 2h-2.5"/>',
    feedback: '<path d="M4 10v5l13 5V5z" fill="#f7d774"/><path d="M7 15.5V20a1.5 1.5 0 0 0 3 0v-3.2M17 5a5.5 5.5 0 0 1 0 15"/>',
    training: '<path d="M12 5 22 9.5 12 14 2 9.5z" fill="#b7d7f2"/><path d="M6.5 11.8V17c0 1.4 2.5 2.8 5.5 2.8s5.5-1.4 5.5-2.8v-5.2M22 9.5V16"/>',
    whatsnew: '<path d="M12 3l1.8 5.2L19 10l-5.2 1.8L12 17l-1.8-5.2L5 10l5.2-1.8z" fill="#f2c94c"/><path d="M18.5 15.5l.9 2.6 2.6.9-2.6.9-.9 2.6-.9-2.6-2.6-.9 2.6-.9z" fill="#b7d7f2" stroke="none"/>',
    info: '<circle cx="12" cy="12" r="9" fill="#e8eff7"/><path d="M12 11v6" stroke="#2b579a" stroke-width="2.2"/><path d="M12 7.6h.1" stroke="#2b579a" stroke-width="2.8"/>',
    update: '<path d="M20 12a8 8 0 1 1-2.3-5.6M20 3v4.5h-4.5"/><path d="M12 8v6M9.5 11.5 12 14l2.5-2.5"/>',
    moon: '<path d="M20 14.5A8.5 8.5 0 1 1 9.5 4a7 7 0 0 0 10.5 10.5z" fill="#33475e"/><path d="M17.5 4l.7 1.8L20 6.5l-1.8.7-.7 1.8-.7-1.8L15 6.5l1.8-.7z" fill="#f2c94c" stroke="none"/>',
    power: '<path d="M12 3v8" stroke="#c00000" stroke-width="2.2"/><path d="M6.3 6.5a8 8 0 1 0 11.4 0"/>'
};

function iconSvg(name: string): string {
    const inner = ICON_PATHS[name] ?? ICON_PATHS.doc;
    return `<svg viewBox="0 0 24 24" fill="none" stroke="#595959" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${inner}</svg>`;
}

/** Label -> icon name for every ribbon button. */
const BUTTON_ICONS: Record<string, string> = {
    Paste: "paste", Copy: "copy", Cut: "cut", "Format Painter": "painter",
    "• List": "bullets", "1. List": "numbering", "❝ Quote": "comment", "¶": "pilcrow",
    Find: "find", Replace: "replace", Select: "select", Search: "find",
    "Cover Page": "page", "Blank Page": "page", "Page Break": "breaks", "Date & Time": "calendar",
    Table: "table", "Quick Table": "table", Shapes: "shapes", Icons: "star", Chart: "chart",
    SmartArt: "smartart", Link: "link", Bookmark: "bookmark", "Cross-reference": "link",
    Header: "header", Footer: "footer", "Page Number": "pageNumber", "Text Box": "textbox",
    "Quick Parts": "quickparts", WordArt: "wordart", "Drop Cap": "dropcap",
    "Signature Line": "signature", Object: "object", Equation: "equation", "Symbol §": "symbol",
    "Code Block": "code", Emoji: "emoji",
    Pen: "pen", Pencil: "pencil", Highlighter: "highlighter", Eraser: "eraser", "Lasso Select": "lasso",
    "Ink to Shape": "shapes", "Ink to Text": "font", "Ink to Math": "equation", Replay: "preview",
    Undo: "undo", Redo: "redo", Clear: "trash", "Save Ink": "save", "Reload Ink": "folder",
    "Bring Forward": "bring", "Send Backward": "send", Subtle: "theme", Moderate: "theme", Intense: "theme",
    "Design Ideas": "idea", "Fill Effects": "palette", "Reset Page": "page", "Reset Design": "rotate",
    "Reset Fonts": "font", "Set as Default": "check", Watermark: "watermark",
    "Page Color": "palette", "Page Borders": "borders", Effects: "effects",
    Save: "save", "Save As .md": "doc", "Export .doc": "doc", Print: "print", "Copy Link": "link",
    "Choose Word File": "folder", "Toggle Disguise": "preview", "Set Hotkey": "keyboard", "Clear File": "trash",
    "Word Count": "count", Spelling: "spelling", Thesaurus: "book", "Read Aloud": "speaker",
    "Check Accessibility": "accessibility", "Comments Pane": "comment", "New Comment": "comment",
    "Delete Comment": "trash", Previous: "undo", Next: "redo", "Track Changes": "pen",
    "Accept All": "check", "Reject All": "cross", Spellcheck: "spelling", Translate: "globe",
    "Restrict Editing": "lock", "Mark as Final": "flag",
    "Read Mode": "read", "Print Layout": "page", "Web Layout": "globe", Outline: "outline", Draft: "draft",
    "Navigation Pane": "selectionPane", "Server List": "monitor", Ruler: "ruler", "Status Bar": "statusbar",
    "TOC Numbers": "count", Gridlines: "grid", "Channel Icons": "tag", "Role Colors": "palette",
    "Profile Tags": "tag", "100%": "find", "One Page": "page", "Page Width": "size",
    "Multiple Pages": "pages", "New Window": "window", "Focus Mode": "focus", "Full Screen": "fullscreen",
    "Arrange All": "window", Split: "split", "Switch Windows": "switch", Avatars: "avatar", Serif: "font",
    "Insert Table of Contents": "toc", "Update Table": "toc", "Add Text H1": "font", H2: "font",
    "Insert Footnote": "footnote", Endnote: "footnote", "Next Footnote": "footnote", "Insert Notes": "footnote",
    "Add Source": "citation", "Insert Citation": "citation", Bibliography: "book", "Clear Sources": "trash",
    "Insert Caption": "caption", "Table of Figures": "caption", "Mark Entry": "index", "Insert Index": "index",
    "Mark Citation": "citation", "Insert Table of Authorities": "toc",
    Envelopes: "envelope", Labels: "labels", "Select Recipients: Members": "people",
    "Edit Recipient List": "people", "Greeting Line": "greeting", "Address Block": "envelope",
    "Highlight Merge Fields": "highlighter", "Match Fields": "mergeField", "Update Labels": "labels",
    "Check for Errors": "check", "Insert Next Merged Message": "envelope", "Copy All Merged": "copy",
    "Download Merged": "download", "Copy PNG": "picture", "Download PNG": "download",
    Columns: "columns", Breaks: "breaks", "Line Numbers": "lineNumbers", "Selection Pane": "selectionPane",
    "Decrease Indent": "outdent", "Increase Indent": "indent", Decrease: "outdent", Increase: "indent",
    Left: "alignLeft", Center: "alignCenter", Right: "alignRight", Justify: "alignJustify",
    "Clear Formatting": "clearFormat", Highlight: "highlighter",
    "◀ Prev": "undo", "Next ▶": "redo",
    Help: "help", "Contact Support": "support", Feedback: "feedback",
    "Show Training": "training", "What's New": "whatsnew",
    "Keyboard Shortcuts": "keyboard", Troubleshooting: "help",
    "About WordCord": "info", "Check for Updates": "update", "Tell Me": "find",
    "Switch Modes": "moon", "Turn Off Theme": "power"
};

function iconForLabel(label: string): string {
    if (BUTTON_ICONS[label]) return BUTTON_ICONS[label];
    const lower = label.toLowerCase();
    if (lower.includes("table")) return "table";
    if (lower.includes("page")) return "page";
    if (lower.includes("comment")) return "comment";
    if (lower.includes("copy")) return "copy";
    if (lower.includes("download")) return "download";
    if (lower.includes("insert")) return "doc";
    if (lower.includes("clear") || lower.includes("delete")) return "trash";
    if (lower.includes("reset")) return "rotate";
    return "";
}

function button(label: string, title: string, onClick: () => void, className = ""): HTMLButtonElement {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = `vc-wordcord-btn ${className}`.trim();
    btn.title = title;
    const skipIcon =
        className.includes("vc-wordcord-tab") ||
        className.includes("vc-wordcord-collapse") ||
        className.includes("vc-wordcord-share") ||
        className.includes("vc-wordcord-swatch");
    const icon = skipIcon || className.includes("vc-wordcord-style") ? "" : iconForLabel(label);
    if (icon) {
        const ico = el("span", "vc-wordcord-btn-ico");
        ico.innerHTML = iconSvg(icon);
        btn.append(ico, el("span", "vc-wordcord-btn-label", label));
    } else {
        btn.textContent = label;
    }
    // Keep the chat textbox selection alive while clicking ribbon buttons.
    btn.addEventListener("mousedown", e => e.preventDefault());
    btn.addEventListener("click", onClick);
    return btn;
}

function group(label: string, ...children: Node[]): El {
    const wrap = el("div", "vc-wordcord-group");
    const body = el("div", "vc-wordcord-group-body");
    body.append(...children);
    const labelRow = el("div", "vc-wordcord-group-label");
    labelRow.append(el("span", "", label), el("span", "vc-wordcord-group-launcher", "↘"));
    wrap.append(body, labelRow);
    return wrap;
}

function stack(...children: Node[]): El {
    const wrap = el("div", "vc-wordcord-stack");
    wrap.append(...children);
    return wrap;
}

function row(...children: Node[]): El {
    const wrap = el("div", "vc-wordcord-row");
    wrap.append(...children);
    return wrap;
}

/* ------------------------------------------------------------------ */
/* Talking to the Discord chat textbox (Slate contenteditable)         */
/* ------------------------------------------------------------------ */

function chatBox(): HTMLElement | null {
    return document.querySelector<HTMLElement>('[role="textbox"][contenteditable="true"]');
}

function insertIntoChat(text: string) {
    if (disguiseActive) {
        // Shared real ribbon: inserts go into the disguise document.
        if (text.includes("| ---")) {
            disguiseExec(
                "insertHTML",
                '<table class="wc-doc-table"><tr><td>Column 1</td><td>Column 2</td></tr><tr><td>Cell</td><td>Cell</td></tr></table><p><br></p>'
            );
        } else if (text.trim() === "---") {
            disguiseExec("insertHTML", "<hr><p><br></p>");
        } else {
            disguiseExec("insertText", text);
        }
        return;
    }
    const box = chatBox();
    if (!box) return;
    box.focus();
    // execCommand("insertText") fires the beforeinput events Slate listens to.
    document.execCommand("insertText", false, text);
}

/** Wrap the current selection (or a placeholder) in markdown markers.
 *  In disguise mode the same ribbon buttons apply real rich-text formatting. */
function wrapSelection(before: string, after = before, placeholder = "text") {
    if (disguiseActive) {
        const commands: Record<string, string> = {
            "**": "bold",
            "*": "italic",
            "__": "underline",
            "~~": "strikeThrough",
            "***": "bold"
        };
        if (commands[before]) {
            disguiseExec(commands[before]);
            if (before === "***") disguiseExec("italic");
        } else if (before === "`") {
            disguiseExec("fontName", "Consolas");
        } else if (before === "||") {
            disguiseExec("hiliteColor", "#ffff00");
        } else if (before === "[") {
            insertDisguiseLink();
        } else if (before.startsWith("```")) {
            disguiseExec("fontName", "Consolas");
            disguiseExec("insertText", placeholder);
        } else {
            disguiseExec("insertText", placeholder);
        }
        return;
    }
    const box = chatBox();
    if (!box) return;
    const selected = window.getSelection()?.toString() ?? "";
    box.focus();
    document.execCommand("insertText", false, `${before}${selected || placeholder}${after}`);
}

function prefixLine(prefix: string, placeholder = "Heading") {
    if (disguiseActive) {
        const blocks: Record<string, string> = {
            "# ": "H1",
            "## ": "H2",
            "> ": "BLOCKQUOTE",
            ">>> ": "BLOCKQUOTE"
        };
        if (blocks[prefix]) {
            disguiseExec("formatBlock", blocks[prefix]);
            if (!window.getSelection()?.toString()) disguiseExec("insertText", placeholder);
        } else {
            disguiseExec("insertText", `${prefix}${placeholder}`);
        }
        return;
    }
    const selected = window.getSelection()?.toString() ?? "";
    insertIntoChat(`${prefix}${selected || placeholder}`);
}

function replaceSelection(text: string) {
    if (disguiseActive) {
        disguiseExec("insertText", text);
        return;
    }
    const box = chatBox();
    if (!box) return;
    box.focus();
    document.execCommand("insertText", false, text);
}

function transformSelection(fn: (s: string) => string, placeholder = "text") {
    const selected = window.getSelection()?.toString() ?? "";
    replaceSelection(fn(selected || placeholder));
}

let caseMode = 0;
function cycleCase() {
    const transforms = [
        (s: string) => s.toUpperCase(),
        (s: string) => s.toLowerCase(),
        (s: string) => s.replace(/\b\w/g, c => c.toUpperCase())
    ];
    transformSelection(transforms[caseMode++ % transforms.length]);
}

function adjustFontSize(delta: number) {
    const current = parseFloat(getComputedStyle(document.body).getPropertyValue("--wc-font-size")) || 14.5;
    setVar("--wc-font-size", `${Math.max(9, Math.min(32, current + delta)).toFixed(1)}px`);
}

function readAloud() {
    if (!("speechSynthesis" in window)) return;
    const selected = window.getSelection()?.toString().trim();
    const text = selected || visibleMessages().map(m => `${m.author}: ${m.text}`).join(". ");
    if (!text) return;
    window.speechSynthesis.cancel();
    window.speechSynthesis.speak(new SpeechSynthesisUtterance(text));
}

/* ------------------------------------------------------------------ */
/* Document actions (File tab)                                         */
/* ------------------------------------------------------------------ */

function channelName(): string {
    const heading = document.querySelector<HTMLElement>(
        '[class*="title_"] h1, [class*="children_"] h1, h1[class*="title_"]'
    );
    const fromHeading = heading?.textContent?.trim();
    if (fromHeading) return fromHeading;
    // document.title looks like "(3) #general | Server | Discord"
    const fromTitle = document.title
        .replace(/^\(\d+\)\s*/, "")
        .split("|")[0]
        .trim()
        .replace(/^#/, "");
    return fromTitle || "Document1";
}

function visibleMessages(): { author: string; text: string }[] {
    const items = document.querySelectorAll<HTMLElement>(
        'li[id^="chat-messages-"], [class*="messageListItem_"]'
    );
    const out: { author: string; text: string }[] = [];
    let lastAuthor = "";
    items.forEach(item => {
        const author =
            item.querySelector<HTMLElement>('[class*="username_"]')?.textContent?.trim() || lastAuthor;
        if (author) lastAuthor = author;
        const text = item
            .querySelector<HTMLElement>('[id^="message-content-"], [class*="messageContent_"]')
            ?.textContent?.trim();
        if (text) out.push({ author, text });
    });
    return out;
}

function wordCount(): number {
    return visibleMessages()
        .map(m => m.text)
        .join(" ")
        .split(/\s+/)
        .filter(Boolean).length;
}

function download(filename: string, content: string, type: string) {
    const url = URL.createObjectURL(new Blob([content], { type }));
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function exportMarkdown() {
    const name = channelName();
    const lines = visibleMessages().map(m => `**${m.author}**: ${m.text}`);
    download(`${name}.md`, `# ${name}\n\n${lines.join("\n\n")}\n`, "text/markdown");
}

function exportWordDoc() {
    const name = channelName();
    const esc = (s: string) =>
        s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
    const body = visibleMessages()
        .map(m => `<p><b>${esc(m.author)}:</b> ${esc(m.text)}</p>`)
        .join("\n");
    const html =
        `<html xmlns:o="urn:schemas-microsoft-com:office:office" ` +
        `xmlns:w="urn:schemas-microsoft-com:office:word"><head><meta charset="utf-8">` +
        `<title>${esc(name)}</title><style>body{font-family:Calibri;font-size:11pt}` +
        `h1{color:#2b579a}</style></head><body><h1>${esc(name)}</h1>${body}</body></html>`;
    // HTML-based .doc: Word opens it natively, no docx zip needed.
    download(`${name}.doc`, html, "application/msword");
}

/* ------------------------------------------------------------------ */
/* Disguise: show a normal Word document instead of Discord            */
/* ------------------------------------------------------------------ */

interface DisguiseDoc {
    name: string;
    html: string;
}

let disguiseOverlay: El | null = null;
let disguiseContent: El | null = null;
let disguiseTitle: El | null = null;
let disguiseActive = false;
let disguiseDoc: DisguiseDoc | null = null;
let disguiseHotkeyCapture = false;
let disguiseDocVersion = 0;
let disguiseRenderVersion = -1;

const DISGUISE_KEY = "vc-wordcord-disguise-doc";

function loadDisguiseDoc() {
    disguiseDoc = loadJson<DisguiseDoc | null>(DISGUISE_KEY, null);
}

interface DocxCtx {
    files: Record<string, Uint8Array>;
    rels: Map<string, string>;
    numbering: Map<string, "ul" | "ol">;
}

const REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

function parseXml(text: string): Document | null {
    try {
        const doc = new DOMParser().parseFromString(text, "application/xml");
        if (doc.getElementsByTagName("parsererror").length) return null;
        return doc;
    } catch {
        return null;
    }
}

function directChild(parent: Element | null | undefined, localName: string): Element | null {
    if (!parent) return null;
    for (const child of Array.from(parent.children)) {
        if (child.localName === localName) return child;
    }
    return null;
}

function firstLocal(root: Element | null | undefined, localName: string): Element | null {
    if (!root) return null;
    for (const el of Array.from(root.getElementsByTagName("*"))) {
        if (el.localName === localName) return el;
    }
    return null;
}

function attrVal(el: Element | null | undefined, name: string): string {
    if (!el) return "";
    return el.getAttribute(`w:${name}`) ?? el.getAttribute(name) ?? "";
}

function isOn(el: Element | null | undefined): boolean {
    if (!el) return false;
    const v = attrVal(el, "val");
    return !v || !["0", "false", "off", "none"].includes(v.toLowerCase());
}

function cssFont(name: string): string {
    return `"${name.replace(/"/g, "")}", Calibri, "Segoe UI", sans-serif`;
}

function bytesToBase64(bytes: Uint8Array): string {
    let binary = "";
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
        binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
    }
    return btoa(binary);
}

function resolveDocxTarget(target: string): string {
    const base = target.startsWith("/") ? target.slice(1) : `word/${target}`;
    const out: string[] = [];
    for (const part of base.split("/")) {
        if (!part || part === ".") continue;
        if (part === "..") out.pop();
        else out.push(part);
    }
    return out.join("/");
}

function parseRels(files: Record<string, Uint8Array>): Map<string, string> {
    const map = new Map<string, string>();
    const entry = files["word/_rels/document.xml.rels"];
    if (!entry) return map;
    const doc = parseXml(strFromU8(entry));
    if (!doc) return map;
    for (const rel of Array.from(doc.getElementsByTagName("*"))) {
        if (rel.localName !== "Relationship") continue;
        const id = rel.getAttribute("Id");
        const target = rel.getAttribute("Target");
        if (id && target) map.set(id, target);
    }
    return map;
}

function parseNumbering(files: Record<string, Uint8Array>): Map<string, "ul" | "ol"> {
    const map = new Map<string, "ul" | "ol">();
    const entry = files["word/numbering.xml"];
    if (!entry) return map;
    const doc = parseXml(strFromU8(entry));
    if (!doc) return map;
    const abstractFormats = new Map<string, string>();
    for (const abs of Array.from(doc.getElementsByTagName("*"))) {
        if (abs.localName !== "abstractNum") continue;
        const id = abs.getAttribute("w:abstractNumId") ?? abs.getAttribute("abstractNumId");
        const lvl = directChild(abs, "lvl");
        const fmt = directChild(lvl, "numFmt");
        if (id) abstractFormats.set(id, attrVal(fmt, "val"));
    }
    for (const num of Array.from(doc.getElementsByTagName("*"))) {
        if (num.localName !== "num") continue;
        const id = num.getAttribute("w:numId") ?? num.getAttribute("numId");
        const abs = directChild(num, "abstractNumId");
        if (!id) continue;
        const fmt = abstractFormats.get(attrVal(abs, "val")) ?? "";
        map.set(id, fmt === "bullet" ? "ul" : "ol");
    }
    return map;
}

const HIGHLIGHT_COLORS: Record<string, string> = {
    yellow: "#ffff00",
    green: "#00ff00",
    cyan: "#00ffff",
    magenta: "#ff00ff",
    blue: "#0000ff",
    red: "#ff0000",
    darkBlue: "#000080",
    darkCyan: "#008080",
    darkGreen: "#008000",
    darkMagenta: "#800080",
    darkRed: "#800000",
    darkYellow: "#808000",
    darkGray: "#808080",
    lightGray: "#c0c0c0",
    black: "#000000",
    white: "#ffffff"
};

function extractImage(el: Element, ctx: DocxCtx): string {
    const blip = firstLocal(el, "blip");
    const imageData = firstLocal(el, "imagedata");
    const rid =
        blip?.getAttribute("r:embed") ||
        blip?.getAttributeNS(REL_NS, "embed") ||
        imageData?.getAttribute("r:id") ||
        imageData?.getAttributeNS(REL_NS, "id") ||
        "";
    if (!rid) return "";
    const target = ctx.rels.get(rid);
    if (!target) return "";
    const path = resolveDocxTarget(target);
    const bytes = ctx.files[path];
    if (!bytes) return "";
    const ext = path.split(".").pop()?.toLowerCase() ?? "png";
    const mime =
        ext === "jpg" || ext === "jpeg"
            ? "image/jpeg"
            : ext === "gif"
                ? "image/gif"
                : ext === "svg"
                    ? "image/svg+xml"
                    : ext === "webp"
                        ? "image/webp"
                        : "image/png";
    const extent = firstLocal(el, "extent");
    const cx = Number(extent?.getAttribute("cx") ?? "0");
    const px = Math.round(cx / 9525);
    const widthStyle = px > 0 ? `width:min(${px}px, 100%);` : "max-width:100%;";
    return `<img src="data:${mime};base64,${bytesToBase64(bytes)}" style="${widthStyle}height:auto;" alt="">`;
}

function runHtml(run: Element, ctx: DocxCtx): string {
    let html = "";
    for (const child of Array.from(run.children)) {
        switch (child.localName) {
            case "t":
                html += escapeHtml(child.textContent ?? "");
                break;
            case "br":
                html += "<br>";
                break;
            case "tab":
                html += "&emsp;";
                break;
            case "noBreakHyphen":
                html += "-";
                break;
            case "drawing":
            case "pict":
                html += extractImage(child, ctx);
                break;
            default:
                break;
        }
    }
    if (!html) return "";
    const rPr = directChild(run, "rPr");
    if (!rPr) return html;

    const styles: string[] = [];
    const fonts = directChild(rPr, "rFonts");
    const fontName = fonts?.getAttribute("w:ascii") ?? fonts?.getAttribute("w:hAnsi") ?? fonts?.getAttribute("ascii");
    if (fontName) styles.push(`font-family:${cssFont(fontName)}`);
    const size = attrVal(directChild(rPr, "sz"), "val");
    if (size && Number(size) > 0) styles.push(`font-size:${Number(size) / 2}pt`);
    const color = attrVal(directChild(rPr, "color"), "val");
    if (/^[0-9a-fA-F]{6}$/.test(color)) styles.push(`color:#${color}`);
    const highlight = attrVal(directChild(rPr, "highlight"), "val");
    if (HIGHLIGHT_COLORS[highlight]) styles.push(`background-color:${HIGHLIGHT_COLORS[highlight]}`);
    const shading = attrVal(directChild(rPr, "shd"), "fill");
    if (/^[0-9a-fA-F]{6}$/.test(shading)) styles.push(`background-color:#${shading}`);
    if (styles.length) html = `<span style="${styles.join(";")}">${html}</span>`;

    if (isOn(directChild(rPr, "b"))) html = `<strong>${html}</strong>`;
    if (isOn(directChild(rPr, "i"))) html = `<em>${html}</em>`;
    const underline = directChild(rPr, "u");
    if (underline && isOn(underline)) html = `<u>${html}</u>`;
    if (isOn(directChild(rPr, "strike")) || isOn(directChild(rPr, "dstrike"))) html = `<s>${html}</s>`;
    const vertAlign = attrVal(directChild(rPr, "vertAlign"), "val");
    if (vertAlign === "superscript") html = `<sup>${html}</sup>`;
    else if (vertAlign === "subscript") html = `<sub>${html}</sub>`;
    return html;
}

function inlineHtml(node: Element, ctx: DocxCtx): string {
    let html = "";
    for (const child of Array.from(node.children)) {
        switch (child.localName) {
            case "r":
                html += runHtml(child, ctx);
                break;
            case "hyperlink": {
                const id = child.getAttribute("r:id") ?? child.getAttributeNS(REL_NS, "id") ?? "";
                const url = ctx.rels.get(id) ?? "";
                const inner = inlineHtml(child, ctx);
                html += /^https?:\/\//i.test(url) ? `<a href="${escapeHtml(url)}" target="_blank" rel="noreferrer">${inner}</a>` : inner;
                break;
            }
            case "ins":
            case "smartTag":
            case "sdt":
            case "sdtContent":
            case "fldSimple":
                html += inlineHtml(child, ctx);
                break;
            case "del":
            case "pPr":
            case "rPr":
            case "bookmarkStart":
            case "bookmarkEnd":
            case "proofErr":
                break;
            default:
                html += inlineHtml(child, ctx);
                break;
        }
    }
    return html;
}

function paragraphTag(styleId: string): string {
    const s = styleId.toLowerCase();
    if (s.includes("title")) return "h1";
    if (s.includes("subtitle")) return "h2";
    if (s.includes("heading1") || s === "1") return "h1";
    if (s.includes("heading2") || s === "2") return "h2";
    if (s.includes("heading3") || s === "3") return "h3";
    if (s.includes("heading4") || s === "4") return "h4";
    if (s.includes("heading5") || s === "5") return "h5";
    if (s.includes("quote")) return "blockquote";
    return "p";
}

function paragraphBlock(p: Element, ctx: DocxCtx): { html: string; list?: { type: "ul" | "ol" } } {
    const pPr = directChild(p, "pPr");
    const styleId = attrVal(directChild(pPr, "pStyle"), "val");
    const styles: string[] = [];

    const jc = attrVal(directChild(pPr, "jc"), "val");
    if (jc === "center") styles.push("text-align:center");
    else if (jc === "right" || jc === "end") styles.push("text-align:right");
    else if (jc === "both" || jc === "distribute") styles.push("text-align:justify");

    const spacing = directChild(pPr, "spacing");
    if (spacing) {
        const before = Number(attrVal(spacing, "before"));
        const after = Number(attrVal(spacing, "after"));
        if (before > 0) styles.push(`margin-top:${before / 20}pt`);
        if (after > 0) styles.push(`margin-bottom:${after / 20}pt`);
    }

    const ind = directChild(pPr, "ind");
    let indentLeft = 0;
    if (ind) {
        indentLeft = Number(attrVal(ind, "left") || attrVal(ind, "start") || "0");
        if (indentLeft > 0) styles.push(`margin-left:${indentLeft / 20}pt`);
    }

    const content = inlineHtml(p, ctx);
    const numPr = directChild(pPr, "numPr");
    const numId = attrVal(directChild(numPr, "numId"), "val");
    if (numId && numId !== "0") {
        const type = ctx.numbering.get(numId) ?? "ul";
        const level = Number(attrVal(directChild(numPr, "ilvl"), "val") || "0") || 0;
        const levelIndent = Math.max(indentLeft, 360 + level * 360) / 20;
        styles.push(`margin-left:${levelIndent}pt`);
        return {
            list: { type },
            html: `<li style="${styles.join(";")}">${content || "&nbsp;"}</li>`
        };
    }

    if (!content) return { html: "<p>&nbsp;</p>" };
    const tag = paragraphTag(styleId);
    return { html: `<${tag}${styles.length ? ` style="${styles.join(";")}"` : ""}>${content}</${tag}>` };
}

function tableHtml(tbl: Element, ctx: DocxCtx): string {
    let html = '<table class="wc-doc-table">';
    for (const tr of Array.from(tbl.children)) {
        if (tr.localName !== "tr") continue;
        html += "<tr>";
        for (const tc of Array.from(tr.children)) {
            if (tc.localName !== "tc") continue;
            const tcPr = directChild(tc, "tcPr");
            const span = Number(attrVal(directChild(tcPr, "gridSpan"), "val") || "1") || 1;
            const fill = attrVal(directChild(tcPr, "shd"), "fill");
            const attrs: string[] = [];
            if (span > 1) attrs.push(`colspan="${span}"`);
            if (/^[0-9a-fA-F]{6}$/.test(fill)) attrs.push(`style="background-color:#${fill}"`);
            html += `<td${attrs.length ? ` ${attrs.join(" ")}` : ""}>${renderBlocks(tc, ctx)}</td>`;
        }
        html += "</tr>";
    }
    return `${html}</table>`;
}

function renderBlocks(container: Element, ctx: DocxCtx): string {
    let out = "";
    let openList: "ul" | "ol" | null = null;
    const closeList = () => {
        if (openList) {
            out += `</${openList}>`;
            openList = null;
        }
    };
    for (const child of Array.from(container.children)) {
        switch (child.localName) {
            case "p": {
                const block = paragraphBlock(child, ctx);
                if (block.list) {
                    if (openList !== block.list.type) {
                        closeList();
                        openList = block.list.type;
                        out += `<${openList}>`;
                    }
                    out += block.html;
                } else {
                    closeList();
                    out += block.html;
                }
                break;
            }
            case "tbl":
                closeList();
                out += tableHtml(child, ctx);
                break;
            case "sdt":
            case "sdtContent": {
                closeList();
                const content = child.localName === "sdt" ? directChild(child, "sdtContent") : child;
                if (content) out += renderBlocks(content, ctx);
                break;
            }
            default:
                break;
        }
    }
    closeList();
    return out;
}

function extractDocxHtml(data: Uint8Array): string {
    try {
        const files = unzipSync(data);
        const entry = files["word/document.xml"];
        if (!entry) return "<p>(This document has no readable content)</p>";
        const doc = parseXml(strFromU8(entry));
        if (!doc) return "<p>(Could not read this .docx file)</p>";
        const body = doc.getElementsByTagName("w:body")[0] ?? doc.documentElement;
        const ctx: DocxCtx = {
            files,
            rels: parseRels(files),
            numbering: parseNumbering(files)
        };
        return renderBlocks(body, ctx) || "<p>&nbsp;</p>";
    } catch {
        return "<p>(Could not read this .docx file)</p>";
    }
}

function plainTextToHtml(text: string): string {
    return text
        .replace(/\r\n/g, "\n")
        .split("\n")
        .map(line => (line.trim() ? `<p>${escapeHtml(line)}</p>` : "<p>&nbsp;</p>"))
        .join("\n");
}

function documentToHtml(name: string, data: Uint8Array): string {
    if (/\.docx$/i.test(name)) return extractDocxHtml(data);
    const text = new TextDecoder("utf-8").decode(data);
    if (/\.(html?|doc)$/i.test(name) && /<body|<p[\s>]/i.test(text)) {
        const parsed = new DOMParser().parseFromString(text, "text/html");
        parsed.querySelectorAll("script,style").forEach(n => n.remove());
        const parts = [...parsed.querySelectorAll("h1,h2,h3,p,li")]
            .map(n => n.textContent?.trim())
            .filter((x): x is string => Boolean(x));
        if (parts.length) return parts.map(p => `<p>${escapeHtml(p)}</p>`).join("\n");
    }
    if (data.includes(0)) return "<p>(Legacy .doc is not supported — save the file as .docx)</p>";
    return plainTextToHtml(text);
}

async function loadDisguiseFile(file: File) {
    try {
        const data = new Uint8Array(await file.arrayBuffer());
        disguiseDoc = { name: file.name, html: documentToHtml(file.name, data) };
        disguiseDocVersion++;
        saveJson(DISGUISE_KEY, disguiseDoc);
        if (disguiseActive) renderDisguise();
        if (activeTab === "View") renderTab("View");
    } catch {
        // Unreadable file: keep the previous disguise document.
    }
}

function chooseDisguiseFile() {
    const input = document.createElement("input");
    input.type = "file";
    input.accept = ".docx,.doc,.txt,.md,.rtf,.html,.htm";
    input.style.display = "none";
    input.addEventListener("change", () => {
        const file = input.files?.[0];
        if (file) void loadDisguiseFile(file);
        input.remove();
    });
    document.body.append(input);
    input.click();
}

let disguiseSavedRange: Range | null = null;

function saveDisguiseSelection() {
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0 || !disguiseContent) return;
    const range = sel.getRangeAt(0);
    if (disguiseContent.contains(range.commonAncestorContainer)) {
        disguiseSavedRange = range.cloneRange();
    }
}

function restoreDisguiseSelection() {
    if (!disguiseContent) return;
    disguiseContent.focus();
    const sel = window.getSelection();
    if (sel && disguiseSavedRange) {
        sel.removeAllRanges();
        sel.addRange(disguiseSavedRange);
    }
}

function disguiseExec(cmd: string, value?: string) {
    restoreDisguiseSelection();
    try {
        document.execCommand("styleWithCSS", false, "true");
    } catch {
        /* not supported */
    }
    document.execCommand(cmd, false, value);
    saveDisguiseSelection();
}

function dButton(icon: string, label: string, title: string, onClick: () => void, className = ""): HTMLButtonElement {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = `vc-wordcord-disguise-btn ${className}`.trim();
    btn.title = title;
    btn.append(el("span", "vc-wordcord-disguise-btn-ico", icon), el("span", "", label));
    btn.addEventListener("mousedown", e => {
        e.preventDefault();
        saveDisguiseSelection();
    });
    btn.addEventListener("click", onClick);
    return btn;
}

function dSelect(options: string[], title: string, onChange: (v: string) => void): HTMLSelectElement {
    const sel = document.createElement("select");
    sel.className = "vc-wordcord-disguise-select";
    sel.title = title;
    for (const opt of options) {
        const o = document.createElement("option");
        o.value = opt;
        o.textContent = opt;
        sel.append(o);
    }
    sel.addEventListener("mousedown", () => saveDisguiseSelection());
    sel.addEventListener("change", () => {
        restoreDisguiseSelection();
        onChange(sel.value);
        saveDisguiseSelection();
    });
    return sel;
}

function dSwatch(color: string, title: string, onClick: () => void): HTMLButtonElement {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "vc-wordcord-disguise-swatch";
    btn.style.background = color;
    btn.title = title;
    btn.addEventListener("mousedown", e => e.preventDefault());
    btn.addEventListener("click", onClick);
    return btn;
}

function dGroup(label: string, ...children: Node[]): El {
    const wrap = el("div", "vc-wordcord-disguise-group");
    const body = el("div", "vc-wordcord-disguise-group-body");
    body.append(...children);
    wrap.append(body, el("div", "vc-wordcord-disguise-group-label", label));
    return wrap;
}

function insertDisguisePicture() {
    saveDisguiseSelection();
    const input = document.createElement("input");
    input.type = "file";
    input.accept = "image/*";
    input.style.display = "none";
    input.addEventListener("change", () => {
        const file = input.files?.[0];
        if (file) {
            const reader = new FileReader();
            reader.onload = () => {
                disguiseExec("insertHTML", `<img src="${String(reader.result)}" style="max-width:100%;height:auto;">`);
                input.remove();
            };
            reader.readAsDataURL(file);
        } else {
            input.remove();
        }
    });
    document.body.append(input);
    input.click();
}

function insertDisguiseLink() {
    saveDisguiseSelection();
    const url = window.prompt("Link URL", "https://");
    if (!url) return;
    const selected = window.getSelection()?.toString() ?? "";
    if (selected) {
        disguiseExec("createLink", url);
    } else {
        disguiseExec("insertHTML", `<a href="${escapeHtml(url)}" target="_blank" rel="noreferrer">${escapeHtml(url)}</a>`);
    }
}

function ensureDisguiseOverlay(): El {
    if (disguiseOverlay) return disguiseOverlay;

    const root = el("div", "vc-wordcord-disguise");

    // Slim document bar only — the header/ribbon above is the real
    // WordCord ribbon, shared with normal mode (no fake second header).
    const bar = el("div", "vc-wordcord-disguise-bar");
    disguiseTitle = el("div", "vc-wordcord-disguise-title", "Document1 - Word");
    const hint = el(
        "div",
        "vc-wordcord-disguise-hint",
        "Đang dùng ribbon thật phía trên để sửa tài liệu này"
    );
    const openBtn = button("Choose Word File", "Pick a .docx/.doc/.txt file", chooseDisguiseFile);
    const exitBtn = button("Exit Disguise", "Back to Discord", () => setDisguise(false));
    bar.append(disguiseTitle, hint, openBtn, exitBtn);

    const canvas = el("div", "vc-wordcord-disguise-canvas");
    const page = el("div", "vc-wordcord-disguise-page");
    disguiseContent = el("div", "vc-wordcord-disguise-content");
    disguiseContent.contentEditable = "true";
    disguiseContent.spellcheck = false;
    for (const ev of ["mouseup", "keyup", "input"]) {
        disguiseContent.addEventListener(ev, saveDisguiseSelection);
    }
    page.append(disguiseContent);
    canvas.append(page);

    root.append(bar, canvas);
    document.body.append(root);
    disguiseOverlay = root;
    return root;
}

function renderDisguise() {
    ensureDisguiseOverlay();
    if (!disguiseContent || !disguiseTitle) return;
    const docTitle = disguiseDoc
        ? `${disguiseDoc.name.replace(/\.(docx?|txt|md|rtf|html?)$/i, "")} - Word`
        : "Document1 - Word";
    disguiseTitle.textContent = docTitle;
    if (titleLabel) titleLabel.textContent = docTitle;
    if (disguiseRenderVersion === disguiseDocVersion && disguiseContent.innerHTML) return;
    disguiseRenderVersion = disguiseDocVersion;
    disguiseContent.innerHTML =
        disguiseDoc?.html ||
        "<h1>Document1</h1><p>Select a Word document in WordCord → View → Disguise.</p>";
    disguiseSavedRange = null;
}

function setDisguise(active: boolean) {
    disguiseActive = active;
    document.body.classList.toggle("vc-wordcord-disguised", active);
    if (active) {
        // The disguise shares the real WordCord header: make sure the
        // ribbon exists even if the user had hidden it in settings.
        if (!ribbon) {
            ribbon = buildRibbon();
            document.body.append(ribbon);
            renderTab(activeTab);
        }
        document.body.classList.add("vc-wordcord-ribbon-on");
        renderDisguise();
        disguiseContent?.focus();
    } else {
        // Restore ribbon/status visibility from the user's settings.
        applySettings();
    }
}

function toggleDisguise() {
    setDisguise(!disguiseActive);
}

function parseHotkey(hotkey: string) {
    const parts = hotkey.split("+").map(s => s.trim().toLowerCase()).filter(Boolean);
    const modifiers = ["ctrl", "control", "alt", "shift", "meta", "win", "cmd", "command"];
    const key = parts.find(p => !modifiers.includes(p)) ?? "";
    return {
        ctrl: parts.some(p => p === "ctrl" || p === "control"),
        alt: parts.includes("alt"),
        shift: parts.includes("shift"),
        meta: parts.some(p => p === "meta" || p === "win" || p === "cmd" || p === "command"),
        key: key === "space" ? " " : key
    };
}

function matchesHotkey(e: KeyboardEvent, hotkey: string) {
    const h = parseHotkey(hotkey);
    if (!h.key) return false;
    const pressed = e.key.toLowerCase();
    return (
        e.ctrlKey === h.ctrl &&
        e.altKey === h.alt &&
        e.shiftKey === h.shift &&
        e.metaKey === h.meta &&
        pressed === h.key
    );
}

function formatHotkey(e: KeyboardEvent) {
    const parts: string[] = [];
    if (e.ctrlKey) parts.push("Ctrl");
    if (e.altKey) parts.push("Alt");
    if (e.shiftKey) parts.push("Shift");
    if (e.metaKey) parts.push("Win");
    parts.push(e.key.length === 1 ? e.key.toUpperCase() : e.key);
    return parts.join("+");
}

function onGlobalKeyDown(e: KeyboardEvent) {
    if (disguiseHotkeyCapture) {
        if (["Control", "Alt", "Shift", "Meta"].includes(e.key)) return;
        e.preventDefault();
        e.stopPropagation();
        if (e.key !== "Escape") {
            settings.store.disguiseHotkey = formatHotkey(e);
        }
        disguiseHotkeyCapture = false;
        if (activeTab === "View") renderTab("View");
        return;
    }
    if (settings.store.themeEnabled && settings.store.disguiseHotkey && matchesHotkey(e, settings.store.disguiseHotkey)) {
        e.preventDefault();
        e.stopPropagation();
        toggleDisguise();
    }
}

/* ------------------------------------------------------------------ */
/* Ribbon                                                              */
/* ------------------------------------------------------------------ */

let ribbon: El | null = null;
let statusBar: El | null = null;
let ribbonBody: El | null = null;
let titleLabel: El | null = null;
let statusInfo: El | null = null;
let zoomLabel: El | null = null;
let zoom = 100;
let paperOrientation: "portrait" | "landscape" = "portrait";
let activeTab = "Home";
let tickTimer: ReturnType<typeof setInterval> | null = null;

function setVar(name: string, value: string) {
    document.body.style.setProperty(name, value);
}

function applyZoom(next: number) {
    zoom = Math.min(150, Math.max(60, Math.round(next)));
    // Zoom scales the paper width and the body font together, like Word.
    const base = parseInt(settings.store.paperSize, 10) || 816;
    const orient = paperOrientation === "landscape" ? 1.294 : 1;
    setVar("--wc-paper-width", `${Math.round((base * zoom * orient) / 100)}px`);
    setVar("--wc-font-size", `${((14.5 * zoom) / 100).toFixed(1)}px`);
    if (zoomLabel) zoomLabel.textContent = `${zoom}%`;
    const slider = statusBar?.querySelector<HTMLInputElement>(".vc-wordcord-zoom");
    if (slider && Number(slider.value) !== zoom) slider.value = String(zoom);
}

/* ------------------------------------------------------------------ */
/* Print Layout pagination: the message list is split into separate    */
/* sheets. A page-break spacer (page footer, gray canvas gap, next     */
/* page header) is inserted between messages whenever the current      */
/* page fills up, so messages never straddle two pages. Web Layout /  */
/* Draft remove the spacers and the paper is one continuous sheet.     */
/* ------------------------------------------------------------------ */

let pageCount = 1;
let paginateSignature = "";

function pageContentHeight(): number {
    const base = parseInt(settings.store.paperSize, 10) || 816;
    const width = (base * zoom) / 100;
    // A4 (794) is taller than Letter (816); wide/narrow keep Letter ratio.
    const ratio = base === 794 ? 1.414 : 11 / 8.5;
    const landscape = paperOrientation === "landscape" ? 1 / ratio : 1;
    // Subtract the sheet's top/bottom padding (page margins).
    return Math.max(420, Math.round(width * ratio * landscape) - 124);
}

function removePageBreaks() {
    document
        .querySelectorAll(".vc-wordcord-pagebreak")
        .forEach(node => node.remove());
    pageCount = 1;
    paginateSignature = "";
}

function paginatePaper() {
    if (!settings.store.themeEnabled || disguiseActive) return;
    const inner = document.querySelector<HTMLElement>('[class*="scrollerInner_"]');
    if (!inner) return;
    if (!settings.store.pageLayout) {
        if (inner.querySelector(".vc-wordcord-pagebreak")) removePageBreaks();
        return;
    }
    const children = Array.from(inner.children).filter(
        child => !child.classList.contains("vc-wordcord-pagebreak")
    ) as HTMLElement[];
    const signature = `${location.pathname}|${children.length}|${inner.scrollHeight}|${zoom}|${settings.store.paperSize}|${paperOrientation}`;
    if (signature === paginateSignature) return;
    paginateSignature = signature;

    inner.querySelectorAll(".vc-wordcord-pagebreak").forEach(node => node.remove());
    const usable = pageContentHeight();
    let used = 0;
    let page = 1;
    for (const child of children) {
        const height = child.offsetHeight;
        if (!height) continue;
        if (used > 0 && used + height > usable) {
            const brk = document.createElement("div");
            brk.className = "vc-wordcord-pagebreak";
            brk.dataset.page = String(page);
            brk.setAttribute("aria-hidden", "true");
            inner.insertBefore(brk, child);
            page++;
            used = 0;
        }
        used += height;
    }
    pageCount = page;
    // Inserting breaks changed scrollHeight; refresh the signature so
    // the 2s chrome tick does not rebuild until content really changes.
    paginateSignature = `${location.pathname}|${children.length}|${inner.scrollHeight}|${zoom}|${settings.store.paperSize}|${paperOrientation}`;
}

function currentPage(): number {
    const scroller = document.querySelector<HTMLElement>(
        '[class*="messagesWrapper_"] [class*="scroller_"]'
    );
    if (!scroller || pageCount <= 1) return 1;
    const per = pageContentHeight() + 72;
    return Math.min(pageCount, Math.max(1, Math.floor(scroller.scrollTop / per) + 1));
}

function setPageLayout(paginated: boolean) {
    settings.store.pageLayout = paginated;
    document.body.classList.toggle("vc-wordcord-paginated", paginated);
    document.body.classList.toggle("vc-wordcord-web-layout", !paginated);
    paginateSignature = "";
    paginatePaper();
}

function select(
    options: string[],
    value: string,
    title: string,
    onChange: (v: string) => void
): HTMLSelectElement {
    const sel = document.createElement("select");
    sel.className = "vc-wordcord-select";
    sel.title = title;
    for (const opt of options) {
        const o = document.createElement("option");
        o.value = opt;
        o.textContent = opt;
        if (opt === value) o.selected = true;
        sel.append(o);
    }
    sel.addEventListener("change", () => onChange(sel.value));
    return sel;
}

function homeTab(): Node[] {
    const fontFamily = select(
        ["Calibri", "Cambria", "Arial", "Times New Roman", "Consolas"],
        settings.store.serifBody ? "Cambria" : "Calibri",
        "Font",
        v => {
            if (disguiseActive) disguiseExec("fontName", v);
            else updateDesign({ bodyFont: `"${v}", "Segoe UI", sans-serif` });
        }
    );
    fontFamily.classList.add("vc-wordcord-font-family");
    const fontSize = select(
        ["9", "10", "11", "12", "14", "16", "18"],
        "11",
        "Font size (paper only)",
        v => {
            if (disguiseActive) {
                const sizes: Record<string, string> = { "9": "1", "10": "2", "11": "3", "12": "4", "14": "5", "16": "6", "18": "7" };
                disguiseExec("fontSize", sizes[v] ?? "3");
            } else {
                setVar("--wc-font-size", `${(Number(v) * 1.32).toFixed(1)}px`);
            }
        }
    );
    fontSize.classList.add("vc-wordcord-font-size");

    const small = (label: string, title: string, onClick: () => void, className = "") =>
        button(label, title, onClick, `vc-wordcord-btn-small ${className}`.trim());

    // Font color / highlight use Discord ANSI code blocks, the only way
    // Discord renders colored text; pick the nearest ANSI color.
    const ansiCode = (hex: string, background: boolean): number => {
        const n = parseInt(hex.slice(1), 16);
        const r = (n >> 16) & 255, g = (n >> 8) & 255, b = n & 255;
        const max = Math.max(r, g, b), min = Math.min(r, g, b);
        let code = 37;
        if (max - min < 28) code = max > 200 ? 37 : max > 110 ? 90 : 30;
        else if (r === max && g === min) code = 35;
        else if (r === max && b === min) code = g > r * 0.55 ? 33 : 31;
        else if (g === max && b === min) code = 32;
        else if (g === max && r === min) code = 36;
        else if (b === max && g === min) code = 34;
        else code = 36;
        return background ? code + 10 : code;
    };
    const colorWrap = (hex: string, background: boolean) => {
        if (disguiseActive) {
            disguiseExec(background ? "hiliteColor" : "foreColor", hex);
            return;
        }
        const selected = window.getSelection()?.toString() || "text";
        replaceSelection(
            "```ansi\n\u001b[" + ansiCode(hex, background) + "m" + selected + "\u001b[0m\n```"
        );
    };
    const colorButton = (
        kind: "highlight" | "font",
        initial: string,
        title: string
    ): El => {
        let color = initial;
        const wrap = el("span", "vc-wordcord-color-btn");
        const main = document.createElement("button");
        main.type = "button";
        main.className = "vc-wordcord-btn vc-wordcord-btn-small vc-wordcord-color-main";
        main.title = title;
        main.innerHTML =
            kind === "highlight"
                ? '<span class="vc-wordcord-color-a">ab</span>'
                : '<span class="vc-wordcord-color-a">A</span>';
        const bar = el("span", "vc-wordcord-color-bar");
        bar.style.background = color;
        main.append(bar);
        main.addEventListener("mousedown", e => e.preventDefault());
        main.addEventListener("click", () => colorWrap(color, kind === "highlight"));
        const picker = document.createElement("input");
        picker.type = "color";
        picker.className = "vc-wordcord-color-picker";
        picker.title = `${title} — pick a color`;
        picker.value = initial;
        picker.addEventListener("input", () => {
            color = picker.value;
            bar.style.background = color;
        });
        picker.addEventListener("change", () => colorWrap(color, kind === "highlight"));
        wrap.append(main, picker);
        return wrap;
    };

    const subSup = (map: Record<string, string>) => () =>
        transformSelection(s => [...s].map(c => map[c] ?? c).join(""));
    const subscript = subSup({ "0": "₀", "1": "₁", "2": "₂", "3": "₃", "4": "₄", "5": "₅", "6": "₆", "7": "₇", "8": "₈", "9": "₉", "+": "₊", "-": "₋", "=": "₌", "(": "₍", ")": "₎" });
    const superscript = subSup({ "0": "⁰", "1": "¹", "2": "²", "3": "³", "4": "⁴", "5": "⁵", "6": "⁶", "7": "⁷", "8": "⁸", "9": "⁹", "+": "⁺", "-": "⁻", "=": "⁼", "(": "⁽", ")": "⁾" });

    const styleCard = (name: string, preview: string, className: string, onClick: () => void) => {
        const card = document.createElement("button");
        card.type = "button";
        card.className = `vc-wordcord-style-card ${className}`;
        card.title = name;
        card.append(
            el("span", "vc-wordcord-style-preview", preview),
            el("span", "vc-wordcord-style-name", name)
        );
        card.addEventListener("mousedown", e => e.preventDefault());
        card.addEventListener("click", onClick);
        return card;
    };

    return [
        group(
            "Clipboard",
            row(
                button("Paste", "Paste clipboard into the message box", async () => {
                    try {
                        insertIntoChat(await navigator.clipboard.readText());
                    } catch {
                        insertIntoChat("");
                    }
                }, "vc-wordcord-btn-big"),
                stack(
                    button("Cut", "Cut the selected text", () => document.execCommand("cut")),
                    button("Copy", "Copy the selected text", () => {
                        const text = window.getSelection()?.toString();
                        if (text) void navigator.clipboard.writeText(text);
                    }),
                    button("Format Painter", "Copy the selected text to reuse its formatting", () => {
                        const text = window.getSelection()?.toString();
                        if (text) void navigator.clipboard.writeText(text);
                    })
                )
            )
        ),
        group(
            "Font",
            stack(
                row(
                    fontFamily,
                    fontSize,
                    small("A⁺", "Increase paper font size", () => adjustFontSize(1)),
                    small("A⁻", "Decrease paper font size", () => adjustFontSize(-1)),
                    small("Aa", "Change case of the selection", cycleCase),
                    button("Clear Formatting", "Strip markdown markers from the selection", () =>
                        transformSelection(s => s.replace(/[*_~`>#]/g, ""))
                    , "vc-wordcord-btn-small vc-wordcord-icon-only")
                ),
                row(
                    small("B", "Bold  **text**", () => wrapSelection("**"), "vc-wordcord-bold"),
                    small("I", "Italic  *text*", () => wrapSelection("*"), "vc-wordcord-italic"),
                    small("U", "Underline  __text__", () => wrapSelection("__"), "vc-wordcord-underline"),
                    small("S", "Strikethrough  ~~text~~", () => wrapSelection("~~"), "vc-wordcord-strike"),
                    small("x₂", "Subscript", subscript),
                    small("x²", "Superscript", superscript),
                    select(["Text Effects", "Glow", "Shadow", "Outline", "Small Caps"], "Text Effects", "Text Effects and Typography", v => {
                        if (v === "Glow") wrapSelection("***");
                        else if (v === "Shadow") wrapSelection("**");
                        else if (v === "Outline") wrapSelection("__");
                        else if (v === "Small Caps")
                            transformSelection(s => s.toUpperCase().replace(/[A-Z]/g, c => "ᴀʙᴄᴅᴇꜰɢʜɪᴊᴋʟᴍɴᴏᴘǫʀꜱᴛᴜᴠᴡxʏᴢ"["ABCDEFGHIJKLMNOPQRSTUVWXYZ".indexOf(c)] ?? c));
                    }),
                    colorButton("highlight", "#ffff00", "Text Highlight Color"),
                    colorButton("font", "#ff0000", "Font Color")
                )
            )
        ),
        group(
            "Paragraph",
            stack(
                row(
                    button("• List", "Bulleted list", () => { if (disguiseActive) disguiseExec("insertUnorderedList"); else insertIntoChat("- item\n- item"); }, "vc-wordcord-btn-small vc-wordcord-icon-only"),
                    button("1. List", "Numbered list", () => { if (disguiseActive) disguiseExec("insertOrderedList"); else insertIntoChat("1. item\n2. item"); }, "vc-wordcord-btn-small vc-wordcord-icon-only"),
                    small("⇶", "Multilevel list", () => insertIntoChat("1. Item\n   - Sub-item\n2. Item")),
                    button("Decrease Indent", "Decrease paragraph indent", () => {
                        const selected = window.getSelection()?.toString() ?? "Paragraph";
                        replaceSelection(selected.replace(/^\s+/, ""));
                    }, "vc-wordcord-btn-small vc-wordcord-icon-only"),
                    button("Increase Indent", "Increase paragraph indent", () => prefixLine("    ", "Paragraph"), "vc-wordcord-btn-small vc-wordcord-icon-only"),
                    small("A↓", "Sort the selected lines A to Z", () =>
                        transformSelection(s => s.split("\n").sort((a, b) => a.localeCompare(b)).join("\n"))
                    ),
                    small("¶", "Show / hide paragraph marks on the paper", () =>
                        document.body.classList.toggle("vc-wordcord-show-marks")
                    )
                ),
                row(
                    button("Left", "Align left (paper)", () => { if (disguiseActive) disguiseExec("justifyLeft"); else setVar("--wc-text-align", "left"); }, "vc-wordcord-btn-small vc-wordcord-icon-only"),
                    button("Center", "Align center (paper)", () => { if (disguiseActive) disguiseExec("justifyCenter"); else setVar("--wc-text-align", "center"); }, "vc-wordcord-btn-small vc-wordcord-icon-only"),
                    button("Right", "Align right (paper)", () => { if (disguiseActive) disguiseExec("justifyRight"); else setVar("--wc-text-align", "right"); }, "vc-wordcord-btn-small vc-wordcord-icon-only"),
                    button("Justify", "Justify (paper)", () => setVar("--wc-text-align", "justify"), "vc-wordcord-btn-small vc-wordcord-icon-only"),
                    select(["1.0", "1.15", "1.5", "1.55", "2.0"], "1.55", "Line and Paragraph Spacing", v =>
                        updateDesign({ lineHeight: v })
                    ),
                    small("▦", "Shading — quote the selection as a shaded block", () => prefixLine("> ", "Shaded text")),
                    small("⊞", "Borders — insert a horizontal border", () => insertIntoChat("\n---\n"))
                )
            )
        ),
        group(
            "Styles",
            row(
                styleCard("Normal", "AaBbCc", "vc-wordcord-style-normal", () => chatBox()?.focus()),
                styleCard("No Spacing", "AaBbCc", "vc-wordcord-style-nospacing", () =>
                    updateDesign({ lineHeight: "1.15", paraSpacing: "4px" })
                ),
                styleCard("Heading 1", "Heading 1", "vc-wordcord-style-h1", () => prefixLine("# ")),
                styleCard("Heading 2", "Heading 2", "vc-wordcord-style-h2", () => prefixLine("## ")),
                styleCard("Title", "Title", "vc-wordcord-style-title", () => prefixLine("# ", "Title")),
                styleCard("Subtitle", "Subtitle", "vc-wordcord-style-subtitle", () => prefixLine("## ", "Subtitle")),
                styleCard("Quote", "Quote", "vc-wordcord-style-quote", () => prefixLine("> ", "Quote")),
                styleCard("Intense Quote", "Quote", "vc-wordcord-style-intense", () => prefixLine(">>> ", "Intense quote"))
            )
        ),
        group(
            "Editing",
            stack(
                button("Find", "Focus Discord search", () => {
                    document
                        .querySelector<HTMLElement>('[class*="searchBar_"] [role="button"], [class*="search_"] input')
                        ?.click();
                }),
                button("Replace", "Find and replace text in the message box", () => {
                    const find = window.prompt("Find");
                    if (!find) return;
                    const replacement = window.prompt("Replace with") ?? "";
                    const box = chatBox();
                    if (!box) return;
                    const text = box.textContent ?? "";
                    if (!text.includes(find)) return;
                    box.focus();
                    document.execCommand("selectAll");
                    document.execCommand("insertText", false, text.replaceAll(find, replacement));
                }),
                button("Select", "Select all text in the message box", () => {
                    const box = chatBox();
                    box?.focus();
                    document.execCommand("selectAll");
                })
            )
        )
    ];
}

function insertTab(): Node[] {
    const now = () => new Date().toLocaleString();
    const big = (label: string, title: string, onClick: () => void) =>
        button(label, title, onClick, "vc-wordcord-btn-big");
    return [
        group(
            "Pages",
            row(
                big("Cover Page", "Insert a document cover page", () =>
                    insertIntoChat(`# ${channelName()}\n\n*${new Date().toLocaleDateString()}*\n\n---\n`)
                ),
                big("Blank Page", "Insert a page divider", () => insertIntoChat("\n---\n")),
                big("Page Break", "Insert a page break", () => insertIntoChat("\n---\n"))
            )
        ),
        group(
            "Tables",
            big("Table", "Insert a markdown table", () =>
                insertIntoChat("| Column 1 | Column 2 |\n| --- | --- |\n| Cell | Cell |")
            )
        ),
        group(
            "Illustrations",
            row(
                big("Pictures", "Insert a picture", () => {
                    if (disguiseActive) insertDisguisePicture();
                    else wrapSelection("![", "](https://)", "image");
                }),
                big("Shapes", "Insert shape symbols", () => insertIntoChat("■ □ ● ○ ▲ △ ◆ ◇ ")),
                big("Icons", "Insert icon symbols", () => insertIntoChat("★ ✓ ✗ ⚑ ☺ ")),
                big("3D Models", "Insert a 3D model placeholder", () => insertIntoChat("[3D Model]")),
                big("SmartArt", "Insert a simple SmartArt-style list", () =>
                    insertIntoChat("1. Idea\n   - Detail\n2. Idea\n   - Detail")
                ),
                big("Chart", "Insert a text bar chart", () => insertIntoChat("```\n▁▃▅▇█  A B C D E\n```")),
                big("Screenshot", "Copy a PNG of your drawing to paste here", () => void copyDrawingPng())
            )
        ),
        group(
            "Media",
            big("Online Videos", "Insert an online video link", () =>
                wrapSelection("[▶ ", "](https://)", "Watch video")
            )
        ),
        group(
            "Links",
            row(
                big("Link", "[text](url)", () => wrapSelection("[", "](https://)", "link text")),
                big("Bookmark", "Insert a bookmark marker", () => insertIntoChat("🔖 ")),
                big("Cross-reference", "Insert a cross-reference placeholder", () => insertIntoChat("(see )"))
            )
        ),
        group(
            "Comments",
            big("Comment", "Insert a comment block", () => insertIntoChat("> 💬 Comment: "))
        ),
        group(
            "Header & Footer",
            row(
                big("Header", "Insert a header line", () => insertIntoChat("> **Header:** ")),
                big("Footer", "Insert a footer line", () => insertIntoChat("-# Footer: ")),
                big("Page Number", "Insert a page number marker", () => insertIntoChat("Page 1"))
            )
        ),
        group(
            "Text",
            row(
                big("Text Box", "Block quote box", () => prefixLine(">>> ", "Text box")),
                big("Quick Parts", "Insert a reusable text snippet", () =>
                    insertIntoChat(`**Quick Parts**\n- Date: ${new Date().toLocaleDateString()}\n- Author: `)
                ),
                big("WordArt", "Insert decorative WordArt text", () => wrapSelection("***", "***", "WordArt")),
                big("Drop Cap", "Insert a drop-cap marker", () => insertIntoChat("🅐 ")),
                stack(
                    button("Signature Line", "Insert a signature line", () =>
                        insertIntoChat("\n________________________\nSignature")
                    ),
                    button("Date & Time", "Insert the current date and time", () => insertIntoChat(now())),
                    button("Object", "Insert an embedded object marker", () => insertIntoChat("[Object]"))
                )
            )
        ),
        group(
            "Symbols",
            row(
                big("Equation", "Insert an equation", () => insertIntoChat("$E = mc^2$")),
                big("Symbol §", "Insert a symbol", () => insertIntoChat("§ Ω π Δ ✓ ★ ")),
                stack(
                    button("Code Block", "```code```", () => wrapSelection("```\n", "\n```", "code")),
                    button("Emoji", "Insert an emoji", () => insertIntoChat("😀 "))
                )
            )
        )
    ];
}

/* ------------------------------------------------------------------ */
/* Design tab: themes, colors, fonts, watermark, page borders          */
/* ------------------------------------------------------------------ */

interface DesignState {
    accent: string;
    accentDark: string;
    accentLight: string;
    accentHover: string;
    canvas: string;
    paper: string;
    bodyFont: string;
    headingFont: string;
    lineHeight: string;
    paraSpacing: string;
    watermark: string;
    paperBorder: string;
    paperOutline: string;
}

const DESIGN_KEY = "vc-wordcord-design";
const CALIBRI = 'Calibri, Aptos, "Segoe UI", sans-serif';
const CAMBRIA = 'Cambria, Georgia, "Times New Roman", serif';

const defaultDesign: DesignState = {
    accent: "#2b579a",
    accentDark: "#1f4e79",
    accentLight: "#d6e4f0",
    accentHover: "#e8eff7",
    canvas: "#e6e6e6",
    paper: "#ffffff",
    bodyFont: CALIBRI,
    headingFont: CALIBRI,
    lineHeight: "1.55",
    paraSpacing: "18px",
    watermark: "",
    paperBorder: "0 solid transparent",
    paperOutline: "none"
};

function loadDesign(): DesignState {
    try {
        const raw = localStorage.getItem(DESIGN_KEY);
        if (raw) return { ...defaultDesign, ...(JSON.parse(raw) as Partial<DesignState>) };
    } catch {
        /* corrupted storage falls back to the Office theme */
    }
    return { ...defaultDesign };
}

let design: DesignState = loadDesign();
let lastSerifSetting = false;

function saveDesign() {
    try {
        localStorage.setItem(DESIGN_KEY, JSON.stringify(design));
    } catch {
        /* storage full/blocked: design still applies for this session */
    }
}

function applyDesign() {
    setVar("--wc-blue", design.accent);
    setVar("--wc-blue-dark", design.accentDark);
    setVar("--wc-blue-light", design.accentLight);
    setVar("--wc-blue-hover", design.accentHover);
    setVar("--wc-canvas", design.canvas);
    setVar("--wc-paper", design.paper);
    setVar("--wc-body-font", design.bodyFont);
    setVar("--wc-heading-font", design.headingFont);
    setVar("--wc-line-height", design.lineHeight);
    setVar("--wc-para-spacing", design.paraSpacing);
    setVar("--wc-watermark", JSON.stringify(design.watermark));
    setVar("--wc-paper-border", design.paperBorder);
    setVar("--wc-paper-outline", design.paperOutline);
}

function updateDesign(patch: Partial<DesignState>) {
    design = { ...design, ...patch };
    saveDesign();
    applyDesign();
}

const THEMES: Record<string, Partial<DesignState>> = {
    Office: { ...defaultDesign },
    "Word 2021": {
        accent: "#185abd", accentDark: "#124a9c", accentLight: "#d9e7f8", accentHover: "#eaf2fc",
        canvas: "#e9e9e9", paper: "#ffffff", bodyFont: CALIBRI, headingFont: CALIBRI
    },
    Elegant: {
        accent: "#7f6000", accentDark: "#594400", accentLight: "#f2e8c9", accentHover: "#faf3dd",
        canvas: "#e8e2d4", paper: "#fffdf5", bodyFont: CAMBRIA, headingFont: CAMBRIA
    },
    Fresh: {
        accent: "#0e7c66", accentDark: "#095c4c", accentLight: "#cdeee6", accentHover: "#e6f6f2",
        canvas: "#dde8e4", paper: "#ffffff", bodyFont: CALIBRI, headingFont: CALIBRI
    },
    Rose: {
        accent: "#b03060", accentDark: "#822144", accentLight: "#f6d7e2", accentHover: "#fbeaf0",
        canvas: "#eadde2", paper: "#fffafa", bodyFont: CALIBRI, headingFont: CAMBRIA
    },
    Mono: {
        accent: "#404040", accentDark: "#262626", accentLight: "#e0e0e0", accentHover: "#f0f0f0",
        canvas: "#d9d9d9", paper: "#ffffff", bodyFont: 'Arial, "Segoe UI", sans-serif',
        headingFont: 'Arial, "Segoe UI", sans-serif'
    }
};

const ACCENTS: [string, string, string, string][] = [
    ["#2b579a", "#1f4e79", "#d6e4f0", "#e8eff7"],
    ["#0e7c66", "#095c4c", "#cdeee6", "#e6f6f2"],
    ["#7030a0", "#4f2173", "#e4d7f2", "#f1eaf9"],
    ["#b03060", "#822144", "#f6d7e2", "#fbeaf0"],
    ["#c55a11", "#8f410c", "#f8e0cd", "#fdf0e4"],
    ["#404040", "#262626", "#e0e0e0", "#f0f0f0"]
];

function swatch(color: string, title: string, onClick: () => void): HTMLButtonElement {
    const btn = button("", title, onClick, "vc-wordcord-swatch");
    btn.style.background = color;
    return btn;
}

function designTab(): Node[] {
    const themeButtons = Object.entries(THEMES).map(([name, theme]) => {
        const card = document.createElement("button");
        card.type = "button";
        card.className = "vc-wordcord-theme-card";
        card.title = `Apply the ${name} theme`;
        card.style.background = theme.paper ?? "#ffffff";
        const title = el("span", "vc-wordcord-theme-title", "Title");
        title.style.color = theme.accentDark ?? "#1f4e79";
        title.style.fontFamily = theme.headingFont ?? CALIBRI;
        const heading = el("span", "vc-wordcord-theme-heading", "Heading 1");
        heading.style.color = theme.accent ?? "#2b579a";
        heading.style.fontFamily = theme.headingFont ?? CALIBRI;
        const lines = el("span", "vc-wordcord-theme-lines");
        lines.innerHTML = "<i></i><i></i><i></i>";
        card.append(title, heading, lines, el("span", "vc-wordcord-theme-name", name));
        card.addEventListener("mousedown", e => e.preventDefault());
        card.addEventListener("click", () => updateDesign(theme));
        return card;
    });

    const accentSwatches = ACCENTS.map(([accent, accentDark, accentLight, accentHover]) =>
        swatch(accent, `Accent color ${accent}`, () =>
            updateDesign({ accent, accentDark, accentLight, accentHover })
        )
    );

    const fontSets: Record<string, [string, string]> = {
        "Calibri / Calibri": [CALIBRI, CALIBRI],
        "Cambria / Calibri": [CALIBRI, CAMBRIA],
        "Cambria / Cambria": [CAMBRIA, CAMBRIA],
        "Times New Roman": ['"Times New Roman", Times, serif', '"Times New Roman", Times, serif'],
        "Arial": ['Arial, "Segoe UI", sans-serif', 'Arial, "Segoe UI", sans-serif']
    };
    const fontSelect = select(Object.keys(fontSets), "Calibri / Calibri", "Font set (body / headings)", v => {
        const [bodyFont, headingFont] = fontSets[v];
        updateDesign({ bodyFont, headingFont });
    });

    const spacing: Record<string, [string, string]> = {
        Compact: ["1.35", "8px"],
        Default: ["1.55", "18px"],
        Relaxed: ["1.8", "26px"],
        "Double (manuscript)": ["2.0", "10px"]
    };
    const spacingSelect = select(Object.keys(spacing), "Default", "Paragraph spacing", v => {
        const [lineHeight, paraSpacing] = spacing[v];
        updateDesign({ lineHeight, paraSpacing });
    });

    const pageColors = ["#ffffff", "#fffdf5", "#f2f6fb", "#f3f3f3", "#eef7f2", "#fdf2f5"];
    const pageSwatches = pageColors.map(color =>
        swatch(color, `Page color ${color}`, () => updateDesign({ paper: color }))
    );

    const watermarkInput = document.createElement("input");
    watermarkInput.type = "text";
    watermarkInput.className = "vc-wordcord-text-input";
    watermarkInput.placeholder = "Watermark text";
    watermarkInput.value = design.watermark;
    watermarkInput.addEventListener("change", () =>
        updateDesign({ watermark: watermarkInput.value.trim() })
    );
    const watermarkSelect = select(
        ["None", "DRAFT", "CONFIDENTIAL", "DO NOT COPY", "SAMPLE"],
        design.watermark || "None",
        "Watermark",
        v => {
            const text = v === "None" ? "" : v;
            watermarkInput.value = text;
            updateDesign({ watermark: text });
        }
    );

    const borders: Record<string, [string, string]> = {
        None: ["0 solid transparent", "none"],
        Simple: [`1px solid ${design.accent}`, "none"],
        Double: [`3px double ${design.accent}`, "none"],
        "Offset frame": ["1px solid #b4b4b4", `2px solid ${design.accent}`]
    };
    const borderSelect = select(Object.keys(borders), "None", "Page borders", v => {
        const [paperBorder, paperOutline] = borders[v];
        updateDesign({ paperBorder, paperOutline });
    });

    const savedLabel = el("span", "vc-wordcord-mini-label", "Auto-saved");
    let designIdeaIndex = 0;

    return [
        group(
            "Document Formatting",
            row(
                ...themeButtons,
                stack(
                    row(el("span", "vc-wordcord-mini-label", "Colors"), ...accentSwatches),
                    row(el("span", "vc-wordcord-mini-label", "Fonts"), fontSelect),
                    row(el("span", "vc-wordcord-mini-label", "Paragraph Spacing"), spacingSelect),
                    row(
                        button("Effects", "Cycle the page canvas tint", () => {
                            const tints = ["#e6e6e6", "#eef2f7", "#f3efe8", "#e8f2ec", "#f5e9ef"];
                            const next = tints[(tints.indexOf(design.canvas) + 1) % tints.length];
                            updateDesign({ canvas: next });
                        }),
                        button("Design Ideas", "Cycle through the built-in themes", () => {
                            const names = Object.keys(THEMES);
                            designIdeaIndex = (designIdeaIndex + 1) % names.length;
                            updateDesign(THEMES[names[designIdeaIndex]]);
                        })
                    ),
                    row(
                        button("Set as Default", "Save this design for every channel", () => {
                            saveDesign();
                            savedLabel.textContent = "Saved as default";
                        }),
                        savedLabel
                    )
                )
            )
        ),
        group(
            "Variants",
            stack(
                button("Subtle", "Light canvas variant", () => updateDesign({ canvas: "#f3f3f3" })),
                button("Moderate", "Classic Word gray canvas", () => updateDesign({ canvas: "#e6e6e6" })),
                button("Intense", "Darker canvas variant", () => updateDesign({ canvas: "#cfcfcf" }))
            )
        ),
        group(
            "Page Background",
            row(
                button("Watermark", "Apply the watermark text below", () =>
                    updateDesign({ watermark: watermarkInput.value.trim() || "DRAFT" })
                , "vc-wordcord-btn-big"),
                button("Page Color", "Cycle the page color", () => {
                    const next = pageColors[(pageColors.indexOf(design.paper) + 1) % pageColors.length];
                    updateDesign({ paper: next });
                }, "vc-wordcord-btn-big"),
                button("Page Borders", "Cycle page borders: None / Simple / Double / Offset", () => {
                    const names = Object.keys(borders);
                    const current = names.find(n => borders[n][0] === design.paperBorder) ?? "None";
                    const next = names[(names.indexOf(current) + 1) % names.length];
                    const [paperBorder, paperOutline] = borders[next];
                    updateDesign({ paperBorder, paperOutline });
                }, "vc-wordcord-btn-big"),
                stack(
                    row(el("span", "vc-wordcord-mini-label", "Page Color"), ...pageSwatches),
                    row(el("span", "vc-wordcord-mini-label", "Watermark"), watermarkSelect, watermarkInput),
                    row(el("span", "vc-wordcord-mini-label", "Page Borders"), borderSelect),
                    row(
                        button("Reset Page", "Clear page color, borders and outline", () =>
                            updateDesign({ paper: "#ffffff", paperBorder: "0 solid transparent", paperOutline: "none" })
                        ),
                        button("Reset Design", "Back to the Office theme", () => {
                            updateDesign({ ...defaultDesign });
                            renderTab("Design");
                        }),
                        button("Reset Fonts", "Restore Calibri for body and headings", () =>
                            updateDesign({ bodyFont: CALIBRI, headingFont: CALIBRI })
                        )
                    )
                )
            )
        )
    ];
}

/* ------------------------------------------------------------------ */
/* Draw tab: pen / pencil / highlighter / eraser over the paper        */
/* ------------------------------------------------------------------ */

type DrawTool = "select" | "pen" | "pencil" | "highlighter" | "eraser";

interface Stroke {
    tool: Exclude<DrawTool, "select">;
    color: string;
    width: number;
    points: { x: number; y: number }[];
    shape?: "line" | "rect" | "ellipse";
}

let drawTool: DrawTool = "pen";
let drawColor = "#262626";
let drawWidth = 3;
let strokes: Stroke[] = [];
let redoStack: Stroke[] = [];
let lastCleared: Stroke[] = [];
let currentStroke: Stroke | null = null;
let drawCanvas: HTMLCanvasElement | null = null;
let drawChannelKey = "";
let drawRectKey = "";
let replaying = false;

function drawStorageKey() {
    return `vc-wordcord-draw:${location.pathname}`;
}

function loadStrokes() {
    drawChannelKey = location.pathname;
    try {
        const raw = localStorage.getItem(drawStorageKey());
        strokes = raw ? (JSON.parse(raw) as Stroke[]) : [];
    } catch {
        strokes = [];
    }
    redoStack = [];
    lastCleared = [];
}

function saveStrokes() {
    try {
        localStorage.setItem(drawStorageKey(), JSON.stringify(strokes.slice(-200)));
    } catch {
        /* drawing still shows for this session */
    }
}

function chatRect(): DOMRect | null {
    const target =
        document.querySelector<HTMLElement>('[class*="chatContent_"]') ??
        document.querySelector<HTMLElement>('[class*="messagesWrapper_"]');
    return target?.getBoundingClientRect() ?? null;
}

function strokeStyle(ctx: CanvasRenderingContext2D, stroke: Stroke) {
    ctx.strokeStyle = stroke.color;
    ctx.lineCap = "round";
    ctx.lineJoin = "round";
    ctx.globalCompositeOperation = stroke.tool === "eraser" ? "destination-out" : "source-over";
    ctx.globalAlpha = stroke.tool === "highlighter" ? 0.35 : stroke.tool === "pencil" ? 0.75 : 1;
    ctx.lineWidth =
        stroke.tool === "highlighter" || stroke.tool === "eraser"
            ? stroke.width * 5
            : stroke.tool === "pencil"
              ? Math.max(1, stroke.width - 1)
              : stroke.width;
}

function paintStroke(ctx: CanvasRenderingContext2D, stroke: Stroke, upto = Infinity) {
    const pts = stroke.points.slice(0, upto);
    if (pts.length === 0) return;
    strokeStyle(ctx, stroke);
    ctx.beginPath();
    if (stroke.shape === "rect" && pts.length >= 2) {
        const [a, b] = [pts[0], pts[pts.length - 1]];
        ctx.rect(a.x, a.y, b.x - a.x, b.y - a.y);
    } else if (stroke.shape === "ellipse" && pts.length >= 2) {
        const [a, b] = [pts[0], pts[pts.length - 1]];
        ctx.ellipse(
            (a.x + b.x) / 2, (a.y + b.y) / 2,
            Math.abs(b.x - a.x) / 2, Math.abs(b.y - a.y) / 2,
            0, 0, Math.PI * 2
        );
    } else {
        ctx.moveTo(pts[0].x, pts[0].y);
        for (const p of pts.slice(1)) ctx.lineTo(p.x, p.y);
        if (pts.length === 1) ctx.lineTo(pts[0].x + 0.1, pts[0].y + 0.1);
    }
    ctx.stroke();
    ctx.globalAlpha = 1;
    ctx.globalCompositeOperation = "source-over";
}

function redrawDrawing() {
    if (!drawCanvas) return;
    const ctx = drawCanvas.getContext("2d");
    if (!ctx) return;
    const dpr = window.devicePixelRatio || 1;
    ctx.setTransform(1, 0, 0, 1, 0, 0);
    ctx.clearRect(0, 0, drawCanvas.width, drawCanvas.height);
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    for (const stroke of strokes) paintStroke(ctx, stroke);
    if (currentStroke) paintStroke(ctx, currentStroke);
}

function positionDrawCanvas() {
    if (!drawCanvas) return;
    const rect = chatRect();
    if (!rect || rect.width === 0) {
        drawCanvas.style.display = "none";
        return;
    }
    drawCanvas.style.display = "block";
    const key = `${rect.left},${rect.top},${rect.width},${rect.height}`;
    if (key === drawRectKey) return;
    drawRectKey = key;
    const dpr = window.devicePixelRatio || 1;
    drawCanvas.style.left = `${rect.left}px`;
    drawCanvas.style.top = `${rect.top}px`;
    drawCanvas.style.width = `${rect.width}px`;
    drawCanvas.style.height = `${rect.height}px`;
    drawCanvas.width = Math.round(rect.width * dpr);
    drawCanvas.height = Math.round(rect.height * dpr);
    redrawDrawing();
}

function ensureDrawCanvas() {
    if (drawCanvas) {
        positionDrawCanvas();
        return;
    }
    drawCanvas = document.createElement("canvas");
    drawCanvas.className = "vc-wordcord-draw-canvas";
    drawCanvas.style.pointerEvents = drawTool === "select" ? "none" : "auto";

    const pointFromEvent = (e: PointerEvent) => {
        const rect = drawCanvas!.getBoundingClientRect();
        return {
            x: Math.round((e.clientX - rect.left) * 10) / 10,
            y: Math.round((e.clientY - rect.top) * 10) / 10
        };
    };

    drawCanvas.addEventListener("pointerdown", e => {
        if (drawTool === "select" || replaying) return;
        e.preventDefault();
        drawCanvas!.setPointerCapture(e.pointerId);
        currentStroke = {
            tool: drawTool,
            color: drawColor,
            width: drawWidth,
            points: [pointFromEvent(e)]
        };
        redrawDrawing();
    });
    drawCanvas.addEventListener("pointermove", e => {
        if (!currentStroke) return;
        currentStroke.points.push(pointFromEvent(e));
        redrawDrawing();
    });
    const finish = () => {
        if (!currentStroke) return;
        strokes.push(currentStroke);
        currentStroke = null;
        redoStack = [];
        saveStrokes();
        redrawDrawing();
    };
    drawCanvas.addEventListener("pointerup", finish);
    drawCanvas.addEventListener("pointercancel", finish);

    document.body.append(drawCanvas);
    positionDrawCanvas();
}

function setDrawTool(tool: DrawTool) {
    drawTool = tool;
    ensureDrawCanvas();
    if (drawCanvas) {
        drawCanvas.style.pointerEvents = tool === "select" ? "none" : "auto";
        drawCanvas.style.cursor = tool === "select" ? "default" : "crosshair";
    }
    if (activeTab === "Draw") renderTab("Draw");
}

function inkToShape() {
    const stroke = strokes[strokes.length - 1];
    if (!stroke || stroke.points.length < 2) return;
    const xs = stroke.points.map(p => p.x);
    const ys = stroke.points.map(p => p.y);
    const min = { x: Math.min(...xs), y: Math.min(...ys) };
    const max = { x: Math.max(...xs), y: Math.max(...ys) };
    const first = stroke.points[0];
    const last = stroke.points[stroke.points.length - 1];
    const closed = Math.hypot(first.x - last.x, first.y - last.y) < 48;
    if (closed && max.x - min.x > 24 && max.y - min.y > 24) {
        const ratio = (max.x - min.x) / (max.y - min.y);
        stroke.shape = ratio > 0.55 && ratio < 1.8 ? "ellipse" : "rect";
        stroke.points = [min, max];
    } else {
        stroke.shape = "line";
        stroke.points = [first, last];
    }
    saveStrokes();
    redrawDrawing();
}

function replayDrawing() {
    if (!drawCanvas || replaying || strokes.length === 0) return;
    const ctx = drawCanvas.getContext("2d");
    if (!ctx) return;
    replaying = true;
    const total = strokes.reduce((n, s) => n + Math.max(2, s.points.length), 0);
    const started = performance.now();
    const duration = Math.min(4000, Math.max(600, total * 12));
    const frame = (now: number) => {
        const progress = Math.min(1, (now - started) / duration);
        let budget = Math.floor(total * progress);
        const dpr = window.devicePixelRatio || 1;
        ctx.setTransform(1, 0, 0, 1, 0, 0);
        ctx.clearRect(0, 0, drawCanvas!.width, drawCanvas!.height);
        ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
        for (const stroke of strokes) {
            if (budget <= 0) break;
            paintStroke(ctx, stroke, budget);
            budget -= Math.max(2, stroke.points.length);
        }
        if (progress < 1) requestAnimationFrame(frame);
        else {
            replaying = false;
            redrawDrawing();
        }
    };
    requestAnimationFrame(frame);
}

function drawingPngBlob(): Promise<Blob | null> {
    const rect = chatRect();
    const width = Math.round(rect?.width ?? 816);
    const height = Math.round(rect?.height ?? 600);
    const scale = 2;
    const canvas = document.createElement("canvas");
    canvas.width = width * scale;
    canvas.height = height * scale;
    const ctx = canvas.getContext("2d");
    if (!ctx) return Promise.resolve(null);
    ctx.scale(scale, scale);
    ctx.fillStyle = design.paper;
    ctx.fillRect(0, 0, width, height);
    for (const stroke of strokes) {
        if (stroke.tool !== "eraser") paintStroke(ctx, stroke);
    }
    return new Promise(resolve => canvas.toBlob(resolve, "image/png"));
}

async function copyDrawingPng() {
    const blob = await drawingPngBlob();
    if (!blob) return;
    try {
        await navigator.clipboard.write([new ClipboardItem({ "image/png": blob })]);
        chatBox()?.focus();
    } catch {
        downloadDrawingPng();
    }
}

async function downloadDrawingPng() {
    const blob = await drawingPngBlob();
    if (!blob) return;
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `${channelName()}-drawing.png`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function drawTab(): Node[] {
    const tools: [DrawTool, string, string][] = [
        ["select", "Select", "Stop drawing and click Discord normally (Esc)"],
        ["pen", "Pen", "Draw with the pen"],
        ["pencil", "Pencil", "Draw with a thinner, softer pencil"],
        ["highlighter", "Highlighter", "Highlight over the paper"],
        ["eraser", "Eraser", "Erase ink"]
    ];
    const toolButtons = tools.map(([tool, label, title]) =>
        button(label, title, () => setDrawTool(tool),
            `vc-wordcord-btn-big${drawTool === tool ? " vc-wordcord-btn-active" : ""}`)
    );

    const penColors = ["#262626", "#2b579a", "#c00000", "#548235", "#ed7d31", "#7030a0", "#ffc000"];
    const colorSwatches = penColors.map(color => {
        const btn = swatch(color, `Pen color ${color}`, () => {
            drawColor = color;
            if (drawTool === "select" || drawTool === "eraser") drawTool = "pen";
            setDrawTool(drawTool);
        });
        if (drawColor === color) btn.classList.add("vc-wordcord-swatch-active");
        return btn;
    });
    const customColor = document.createElement("input");
    customColor.type = "color";
    customColor.className = "vc-wordcord-color-input";
    customColor.title = "Custom pen color";
    customColor.value = drawColor;
    customColor.addEventListener("input", () => {
        drawColor = customColor.value;
    });

    const thickness = document.createElement("input");
    thickness.type = "range";
    thickness.min = "1";
    thickness.max = "12";
    thickness.value = String(drawWidth);
    thickness.className = "vc-wordcord-thickness";
    thickness.title = "Pen thickness";
    const thicknessLabel = el("span", "vc-wordcord-mini-label", `${drawWidth}px`);
    thickness.addEventListener("input", () => {
        drawWidth = Number(thickness.value);
        thicknessLabel.textContent = `${drawWidth}px`;
    });

    return [
        group("Tools", row(...toolButtons, button("Lasso Select", "Select objects on the paper", () => setDrawTool("select")))),
        group(
            "Pens",
            stack(
                row(...colorSwatches, customColor),
                row(el("span", "vc-wordcord-mini-label", "Thickness"), thickness, thicknessLabel),
                row(
                    button("Thin", "Use a thin pen", () => { drawWidth = 2; renderTab("Draw"); }),
                    button("Medium", "Use a medium pen", () => { drawWidth = 4; renderTab("Draw"); }),
                    button("Thick", "Use a thick pen", () => { drawWidth = 8; renderTab("Draw"); })
                )
            )
        ),
        group(
            "Convert",
            stack(
                button("Ink to Shape", "Turn the last stroke into a line / rectangle / ellipse", inkToShape),
                button("Ink to Text", "Insert a caption for the current drawing", () =>
                    insertIntoChat(`[Drawing: ${strokes.length} stroke${strokes.length === 1 ? "" : "s"}]`)
                ),
                button("Replay", "Replay the drawing stroke by stroke", replayDrawing)
            )
        ),
        group(
            "Edit",
            stack(
                button("Undo", "Undo the last stroke", () => {
                    if (strokes.length === 0 && lastCleared.length > 0) {
                        strokes = lastCleared;
                        lastCleared = [];
                    } else {
                        const stroke = strokes.pop();
                        if (stroke) redoStack.push(stroke);
                    }
                    saveStrokes();
                    redrawDrawing();
                }),
                button("Redo", "Redo the undone stroke", () => {
                    const stroke = redoStack.pop();
                    if (stroke) strokes.push(stroke);
                    saveStrokes();
                    redrawDrawing();
                }),
                button("Clear", "Erase the whole drawing in this channel", () => {
                    lastCleared = strokes;
                    strokes = [];
                    redoStack = [];
                    saveStrokes();
                    redrawDrawing();
                })
            )
        ),
        group(
            "Ink",
            stack(
                button("Save Ink", "Persist the current drawing", () => saveStrokes()),
                button("Reload Ink", "Reload the saved drawing for this channel", () => {
                    loadStrokes();
                    redrawDrawing();
                })
            )
        ),
        group(
            "Arrange",
            stack(
                button("Bring Forward", "Move the last stroke one layer forward", () => {
                    if (strokes.length < 2) return;
                    const i = strokes.length - 1;
                    [strokes[i - 1], strokes[i]] = [strokes[i], strokes[i - 1]];
                    saveStrokes();
                    redrawDrawing();
                }),
                button("Send Backward", "Move the last stroke to the back", () => {
                    const last = strokes.pop();
                    if (!last) return;
                    strokes.unshift(last);
                    saveStrokes();
                    redrawDrawing();
                })
            )
        ),
        group(
            "Insert Drawing",
            stack(
                button("Copy PNG", "Copy the drawing, then Ctrl+V in the chat to send it", () => void copyDrawingPng()),
                button("Download PNG", "Save the drawing as a PNG file", () => void downloadDrawingPng()),
                el("span", "vc-wordcord-mini-label", "Saved per channel · Esc = Select")
            )
        )
    ];
}

/* ------------------------------------------------------------------ */
/* References tab: TOC, footnotes, citations, captions, index          */
/* ------------------------------------------------------------------ */

function textInput(placeholder: string, width = 130, value = ""): HTMLInputElement {
    const input = document.createElement("input");
    input.type = "text";
    input.className = "vc-wordcord-text-input";
    input.placeholder = placeholder;
    input.title = placeholder;
    input.style.width = `${width}px`;
    input.value = value;
    return input;
}

function loadJson<T>(key: string, fallback: T): T {
    try {
        const raw = localStorage.getItem(key);
        return raw ? (JSON.parse(raw) as T) : fallback;
    } catch {
        return fallback;
    }
}

function saveJson(key: string, value: unknown) {
    try {
        localStorage.setItem(key, JSON.stringify(value));
    } catch {
        /* session-only fallback */
    }
}

function escapeHtml(s: string): string {
    return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

/** Build a Table of Contents from the channel sidebar, Word-style. */
function buildTocText(): string {
    const root = document.querySelector<HTMLElement>("#channels");
    if (!root) return "";
    const lines: string[] = ["Table of Contents", ""];
    let page = 0;
    root
        .querySelectorAll<HTMLElement>('[role="button"][aria-expanded], a[class*="link_"]')
        .forEach(node => {
            const name =
                node.querySelector<HTMLElement>('[class*="name_"]')?.textContent?.trim() ||
                node.textContent?.trim();
            if (!name) return;
            if (node.getAttribute("aria-expanded") !== null) {
                lines.push("", name);
            } else {
                page += 1;
                const entry = `    #${name}`;
                lines.push(`${entry} ${".".repeat(Math.max(3, 42 - entry.length))} ${page}`);
            }
        });
    return lines.join("\n").trim();
}

interface NoteEntry {
    marker: string;
    text: string;
}

function notesKey() {
    return `vc-wordcord-notes:${location.pathname}`;
}

let footnoteCursor = -1;

interface Source {
    author: string;
    year: string;
    title: string;
}

let sources: Source[] = loadJson<Source[]>("vc-wordcord-sources", []);
let citationStyle = "APA";
let refAuthor = "";
let refYear = "";
let refTitle = "";
let captionType = "Figure";
let captionText = "";
let indexTerms: string[] = loadJson<string[]>("vc-wordcord-index", []);
const captionCounters: Record<string, number> = loadJson("vc-wordcord-captions", {
    Figure: 0,
    Table: 0,
    Equation: 0
});

function formatCitation(source: Source, index: number): string {
    switch (citationStyle) {
        case "MLA":
            return `(${source.author})`;
        case "Chicago":
            return `(${source.author} ${source.year})`;
        case "IEEE":
            return `[${index + 1}]`;
        default:
            return `(${source.author}, ${source.year})`;
    }
}

function formatBibliography(source: Source, index: number): string {
    switch (citationStyle) {
        case "MLA":
            return `${source.author}. "${source.title}." ${source.year}.`;
        case "Chicago":
            return `${source.author}. ${source.year}. ${source.title}.`;
        case "IEEE":
            return `[${index + 1}] ${source.author}, "${source.title}," ${source.year}.`;
        default:
            return `${source.author} (${source.year}). ${source.title}.`;
    }
}

function referencesTab(): Node[] {
    const tocStatus = el("span", "vc-wordcord-mini-label", "");

    const noteInput = textInput("Footnote text", 150);
    const insertNote = (kind: "footnote" | "endnote") => {
        const notes = loadJson<NoteEntry[]>(notesKey(), []);
        const count = notes.filter(n =>
            kind === "footnote" ? !n.marker.startsWith("[^e") : n.marker.startsWith("[^e")
        ).length;
        const marker = kind === "footnote" ? `[^${count + 1}]` : `[^e${count + 1}]`;
        notes.push({ marker, text: noteInput.value.trim() || "Note text" });
        saveJson(notesKey(), notes);
        noteInput.value = "";
        insertIntoChat(marker);
    };

    const authorInput = textInput("Author", 90, refAuthor);
    const yearInput = textInput("Year", 52, refYear);
    const titleInput = textInput("Title", 130, refTitle);
    authorInput.addEventListener("input", () => (refAuthor = authorInput.value));
    yearInput.addEventListener("input", () => (refYear = yearInput.value));
    titleInput.addEventListener("input", () => (refTitle = titleInput.value));

    const sourceLabels = sources.length
        ? sources.map(s => `${s.author} (${s.year})`)
        : ["No sources yet"];
    let selectedSource = 0;
    const sourceSelect = select(sourceLabels, sourceLabels[0], "Saved sources", v => {
        selectedSource = Math.max(0, sourceLabels.indexOf(v));
    });
    const styleSelect = select(["APA", "MLA", "Chicago", "IEEE"], citationStyle, "Citation style", v => {
        citationStyle = v;
    });

    const captionInput = textInput("Caption text", 140, captionText);
    captionInput.addEventListener("input", () => (captionText = captionInput.value));
    const captionTypeSelect = select(["Figure", "Table", "Equation"], captionType, "Caption type", v => {
        captionType = v;
    });

    const indexInput = textInput("Index term", 110);
    const indexStatus = el(
        "span",
        "vc-wordcord-mini-label",
        indexTerms.length ? `${indexTerms.length} terms marked` : "No terms marked"
    );

    return [
        group(
            "Table of Contents",
            stack(
                button("Insert Table of Contents", "Insert this server's channels as a TOC into the chat", () => {
                    const toc = buildTocText();
                    if (toc) insertIntoChat("```\n" + toc + "\n```");
                    else tocStatus.textContent = "Open a server first";
                }),
                button("Update Table", "Copy a fresh TOC to the clipboard", () => {
                    const toc = buildTocText();
                    if (toc) {
                        void navigator.clipboard.writeText(toc);
                        tocStatus.textContent = "TOC copied";
                    }
                }),
                row(
                    button("Add Text H1", "Mark the selection as Heading 1", () => prefixLine("# ")),
                    button("H2", "Mark the selection as Heading 2", () => prefixLine("## "))
                ),
                tocStatus
            )
        ),
        group(
            "Footnotes",
            stack(
                noteInput,
                row(
                    button("Insert Footnote", "Insert a [^n] marker and save the note text", () =>
                        insertNote("footnote")
                    ),
                    button("Endnote", "Insert an [^en] endnote marker", () => insertNote("endnote"))
                ),
                row(
                    button("Next Footnote", "Scroll to the next footnote marker on the paper", () => {
                        const hits = [...document.querySelectorAll<HTMLElement>('li[id^="chat-messages-"]')]
                            .filter(m => m.textContent?.includes("[^"));
                        if (hits.length === 0) return;
                        footnoteCursor = (footnoteCursor + 1) % hits.length;
                        const hit = hits[footnoteCursor];
                        hit.scrollIntoView({ block: "center", behavior: "smooth" });
                        hit.style.outline = "2px solid var(--wc-blue, #2b579a)";
                        setTimeout(() => (hit.style.outline = ""), 1600);
                    }),
                    button("Insert Notes", "Append all saved notes to the message", () => {
                        const notes = loadJson<NoteEntry[]>(notesKey(), []);
                        if (notes.length === 0) return;
                        insertIntoChat(
                            "\n\n---\n" + notes.map(n => `${n.marker}: ${n.text}`).join("\n")
                        );
                    })
                )
            )
        ),
        group(
            "Citations & Bibliography",
            stack(
                row(authorInput, yearInput, titleInput),
                row(
                    button("Add Source", "Save this source", () => {
                        if (!refAuthor.trim()) return;
                        sources.push({
                            author: refAuthor.trim(),
                            year: refYear.trim() || "n.d.",
                            title: refTitle.trim() || "Untitled"
                        });
                        saveJson("vc-wordcord-sources", sources);
                        refAuthor = refYear = refTitle = "";
                        renderTab("References");
                    }),
                    styleSelect,
                    sourceSelect
                ),
                row(
                    button("Insert Citation", "Insert an in-text citation for the selected source", () => {
                        const source = sources[selectedSource];
                        if (source) insertIntoChat(formatCitation(source, selectedSource));
                    }),
                    button("Bibliography", "Insert the full bibliography into the chat", () => {
                        if (sources.length === 0) return;
                        insertIntoChat(
                            "**Bibliography**\n" +
                                sources.map((s, i) => formatBibliography(s, i)).join("\n")
                        );
                    }),
                    button("Clear Sources", "Delete all saved sources", () => {
                        sources = [];
                        saveJson("vc-wordcord-sources", sources);
                        renderTab("References");
                    })
                )
            )
        ),
        group(
            "Captions",
            stack(
                row(captionTypeSelect, captionInput),
                row(
                    button("Insert Caption", "Insert an auto-numbered caption", () => {
                        captionCounters[captionType] = (captionCounters[captionType] ?? 0) + 1;
                        saveJson("vc-wordcord-captions", captionCounters);
                        insertIntoChat(
                            `*${captionType} ${captionCounters[captionType]}: ${captionText.trim() || "Caption"}*`
                        );
                        captionText = "";
                        captionInput.value = "";
                    }),
                    button("Cross-reference", "Refer to the latest caption of this type", () => {
                        const n = captionCounters[captionType] ?? 0;
                        if (n > 0) insertIntoChat(`(see ${captionType} ${n})`);
                    })
                ),
                button("Table of Figures", "List Figure/Table captions from visible messages", () => {
                    const found = visibleMessages()
                        .map(m => m.text.match(/(Figure|Table|Equation)\s+\d+[:.][^\n]*/)?.[0])
                        .filter((x): x is string => Boolean(x));
                    insertIntoChat(
                        "**Table of Figures**\n" +
                            (found.length ? found.join("\n") : "No captions in visible messages")
                    );
                })
            )
        ),
        group(
            "Index",
            stack(
                indexInput,
                row(
                    button("Mark Entry", "Mark the selected text (or the typed term) for the index", () => {
                        const term =
                            window.getSelection()?.toString().trim() || indexInput.value.trim();
                        if (!term) return;
                        if (!indexTerms.includes(term)) indexTerms.push(term);
                        saveJson("vc-wordcord-index", indexTerms);
                        indexInput.value = "";
                        indexStatus.textContent = `${indexTerms.length} terms marked`;
                    }),
                    button("Insert Index", "Insert the alphabetical index into the chat", () => {
                        if (indexTerms.length === 0) return;
                        const sorted = [...indexTerms].sort((a, b) => a.localeCompare(b));
                        insertIntoChat("**Index**\n" + sorted.map(t => `- ${t}`).join("\n"));
                    })
                ),
                indexStatus
            )
        ),
        group(
            "Table of Authorities",
            stack(
                button("Mark Citation", "Insert the selected text as a citation authority", () => {
                    const term = window.getSelection()?.toString().trim();
                    insertIntoChat(term ? `*Authority:* ${term}` : "*Authority:* ");
                }),
                button("Insert Table of Authorities", "Insert saved sources as a table of authorities", () => {
                    if (sources.length === 0) {
                        insertIntoChat("**Table of Authorities**\n- No sources saved yet");
                        return;
                    }
                    insertIntoChat(
                        "**Table of Authorities**\n" +
                            sources.map((s, i) => `${i + 1}. ${formatBibliography(s, i)}`).join("\n")
                    );
                })
            )
        ),
        group(
            "Research",
            stack(
                button("Search", "Focus Discord search", () => {
                    document
                        .querySelector<HTMLElement>('[class*="searchBar_"] [role="button"], [class*="search_"] input')
                        ?.click();
                }),
                button("Translate", "Open the selected text in Google Translate", () => {
                    const text = window.getSelection()?.toString().trim() || "Hello";
                    window.open(`https://translate.google.com/?text=${encodeURIComponent(text)}`, "_blank");
                })
            )
        )
    ];
}

/* ------------------------------------------------------------------ */
/* Mailings tab: mail merge for announcements                          */
/* ------------------------------------------------------------------ */

let mailRecipients: string[] = loadJson<string[]>("vc-wordcord-recipients", []);
let mailPreviewIndex = 0;
let mergeTemplate = "";
let mergeIndex = 0;

function serverName(): string {
    const header = document.querySelector<HTMLElement>(
        '[class*="sidebar_"] header [class*="name_"], [class*="sidebar_"] [class*="header_"] [class*="name_"]'
    );
    return header?.textContent?.trim() || document.title.split("|")[1]?.trim() || "Discord";
}

function scrapeMembers(): string[] {
    const names = new Set<string>();
    document
        .querySelectorAll<HTMLElement>('[class*="members_"] [class*="member_"]')
        .forEach(member => {
            const name =
                member.querySelector<HTMLElement>('[class*="name_"], [class*="username_"]')
                    ?.textContent?.trim();
            if (name) names.add(name);
        });
    return [...names];
}

function chatTemplate(): string {
    return chatBox()?.textContent?.trim() ?? "";
}

function renderMerge(template: string, name: string): string {
    return template
        .replaceAll("{{name}}", name || "bạn")
        .replaceAll("{{greeting}}", `Xin chào ${name || "bạn"},`)
        .replaceAll("{{channel}}", `#${channelName()}`)
        .replaceAll("{{server}}", serverName())
        .replaceAll("{{date}}", new Date().toLocaleDateString("vi-VN"));
}

function mailingsTab(): Node[] {
    const status = el("span", "vc-wordcord-mini-label", "");
    const preview = el("div", "vc-wordcord-preview", "Preview: write a template in the chat box, e.g. {{greeting}} ...");
    const counter = el("span", "vc-wordcord-mini-label", "");

    const recipientsInput = textInput("Recipients, comma separated", 210, mailRecipients.join(", "));
    const setRecipients = (names: string[]) => {
        mailRecipients = [...new Set(names.map(n => n.trim()).filter(Boolean))];
        saveJson("vc-wordcord-recipients", mailRecipients);
        recipientsInput.value = mailRecipients.join(", ");
        mailPreviewIndex = 0;
        mergeIndex = 0;
        updatePreview();
    };

    const updatePreview = () => {
        const name = mailRecipients[mailPreviewIndex] ?? "";
        const template = chatTemplate() || mergeTemplate;
        counter.textContent = mailRecipients.length
            ? `Recipient ${mailPreviewIndex + 1} of ${mailRecipients.length}: ${name}`
            : "No recipients yet";
        preview.textContent = template
            ? renderMerge(template, name)
            : "Preview: write a template in the chat box, e.g. {{greeting}} ...";
        preview.title = preview.textContent;
    };

    const checkErrors = (): string[] => {
        const errors: string[] = [];
        const template = chatTemplate() || mergeTemplate;
        if (!template) errors.push("template is empty (write it in the chat box)");
        if (mailRecipients.length === 0) errors.push("no recipients selected");
        const known = ["name", "greeting", "channel", "server", "date"];
        for (const match of template.matchAll(/\{\{(\w+)\}\}/g)) {
            if (!known.includes(match[1])) errors.push(`unknown field {{${match[1]}}}`);
        }
        return errors;
    };

    const startMerge = (): boolean => {
        const errors = checkErrors();
        if (errors.length > 0) {
            status.textContent = `Check: ${errors.join("; ")}`;
            return false;
        }
        if (!mergeTemplate || mergeIndex >= mailRecipients.length) {
            mergeTemplate = chatTemplate();
            mergeIndex = 0;
        }
        return true;
    };

    const printableSheet = (kind: "labels" | "envelopes") => {
        if (mailRecipients.length === 0) {
            status.textContent = "Select recipients first";
            return;
        }
        const items = mailRecipients
            .map(name =>
                kind === "labels"
                    ? `<div class="label"><b>${escapeHtml(name)}</b><br>${escapeHtml(serverName())} · #${escapeHtml(channelName())}</div>`
                    : `<div class="envelope"><div class="from">${escapeHtml(serverName())}</div><div class="to">${escapeHtml(name)}<br>#${escapeHtml(channelName())}</div></div>`
            )
            .join("\n");
        const html =
            `<!doctype html><html><head><meta charset="utf-8"><title>${kind}</title>` +
            `<style>body{font-family:Calibri,sans-serif}.label{display:inline-block;width:240px;height:90px;` +
            `border:1px solid #ccc;padding:14px;margin:6px;vertical-align:top}` +
            `.envelope{width:640px;height:300px;border:1px solid #999;margin:18px auto;position:relative}` +
            `.from{position:absolute;top:18px;left:22px}.to{position:absolute;top:130px;left:240px;font-size:20px}</style>` +
            `</head><body>${items}</body></html>`;
        download(`${kind}-${channelName()}.html`, html, "text/html");
        status.textContent = `${kind} sheet downloaded`;
    };

    queueMicrotask(updatePreview);

    return [
        group(
            "Create",
            stack(
                button("Envelopes", "Download a printable envelope sheet for the recipients", () =>
                    printableSheet("envelopes")
                ),
                button("Labels", "Download a printable label sheet for the recipients", () =>
                    printableSheet("labels")
                )
            )
        ),
        group(
            "Start Mail Merge",
            stack(
                row(
                    button("Select Recipients: Members", "Use the visible member list as recipients", () => {
                        const members = scrapeMembers();
                        if (members.length === 0) {
                            status.textContent = "Open the member list first";
                            return;
                        }
                        setRecipients(members);
                        status.textContent = `${members.length} recipients from member list`;
                    }),
                    button("Clear", "Clear the recipient list", () => setRecipients([]))
                ),
                row(
                    recipientsInput,
                    button("Edit Recipient List", "Use the typed comma-separated list", () =>
                        setRecipients(recipientsInput.value.split(","))
                    )
                ),
                row(
                    el("span", "vc-wordcord-mini-label", "Type"),
                    select(["Letters", "Envelopes", "Labels", "Email"], "Letters", "Mail merge type", v => {
                        status.textContent = `Merge type: ${v}`;
                    }),
                    button("Match Fields", "Check that merge fields match the template", () => {
                        const errors = checkErrors();
                        status.textContent = errors.length ? `Check: ${errors.join("; ")}` : "Fields matched";
                    }),
                    button("Update Labels", "Re-apply the template to every recipient", () => {
                        updatePreview();
                        status.textContent = "Labels updated";
                    })
                )
            )
        ),
        group(
            "Write & Insert Fields",
            stack(
                row(
                    button("Greeting Line", "Insert {{greeting}}", () => insertIntoChat("{{greeting}} ")),
                    button("Address Block", "Insert server + channel block", () =>
                        insertIntoChat("{{server}} · {{channel}}\n")
                    ),
                    button("Highlight Merge Fields", "Tint the chat box while editing merge fields", () => {
                        document.body.classList.toggle("vc-wordcord-highlight-fields");
                    })
                ),
                row(
                    ...["name", "channel", "server", "date"].map(field =>
                        button(`{{${field}}}`, `Insert merge field ${field}`, () =>
                            insertIntoChat(`{{${field}}}`)
                        )
                    )
                )
            )
        ),
        group(
            "Preview Results",
            stack(
                preview,
                row(
                    button("◀ Prev", "Preview the previous recipient", () => {
                        if (mailRecipients.length === 0) return;
                        mailPreviewIndex =
                            (mailPreviewIndex - 1 + mailRecipients.length) % mailRecipients.length;
                        updatePreview();
                    }),
                    button("Next ▶", "Preview the next recipient", () => {
                        if (mailRecipients.length === 0) return;
                        mailPreviewIndex = (mailPreviewIndex + 1) % mailRecipients.length;
                        updatePreview();
                    }),
                    button("Check for Errors", "Validate template and recipients", () => {
                        const errors = checkErrors();
                        status.textContent = errors.length
                            ? `Check: ${errors.join("; ")}`
                            : "No errors — ready to merge";
                        updatePreview();
                    })
                ),
                counter
            )
        ),
        group(
            "Finish",
            stack(
                button("Insert Next Merged Message", "Put the next recipient's message in the chat box — you press Enter to send", () => {
                    if (!startMerge()) return;
                    const name = mailRecipients[mergeIndex];
                    const box = chatBox();
                    if (!box) return;
                    box.focus();
                    document.execCommand("selectAll");
                    document.execCommand("insertText", false, renderMerge(mergeTemplate, name));
                    mergeIndex += 1;
                    status.textContent =
                        mergeIndex >= mailRecipients.length
                            ? `Last one inserted (${name}) — merge complete after you send it`
                            : `Inserted for ${name} (${mergeIndex}/${mailRecipients.length}) — Enter to send, then Insert Next again`;
                }),
                row(
                    button("Copy All Merged", "Copy every merged message to the clipboard", () => {
                        if (!startMerge()) return;
                        const all = mailRecipients
                            .map(name => renderMerge(mergeTemplate, name))
                            .join("\n\n---\n\n");
                        void navigator.clipboard.writeText(all);
                        status.textContent = `${mailRecipients.length} merged messages copied`;
                    }),
                    button("Download Merged", "Download every merged message as a document", () => {
                        if (!startMerge()) return;
                        const all = mailRecipients
                            .map(name => `## ${name}\n\n${renderMerge(mergeTemplate, name)}`)
                            .join("\n\n");
                        download(`mail-merge-${channelName()}.md`, all, "text/markdown");
                        status.textContent = "Merged document downloaded";
                    })
                ),
                status
            )
        )
    ];
}

function layoutTab(): Node[] {
    const big = (label: string, title: string, onClick: () => void) =>
        button(label, title, onClick, "vc-wordcord-btn-big");
    const indent = (prefix: string) => () => {
        const selected = window.getSelection()?.toString() ?? "Paragraph";
        replaceSelection(prefix ? `${prefix}${selected}` : selected.replace(/^\s+/, ""));
    };
    const cycle = <T,>(values: T[], current: () => T, apply: (v: T) => void) => () => {
        const i = values.indexOf(current());
        apply(values[(i + 1) % values.length]);
    };

    return [
        group(
            "Page Setup",
            row(
                big("Margins", "Cycle paper margins: Normal / Narrow / Wide", cycle(
                    ["72px", "40px", "110px"],
                    () => document.body.style.getPropertyValue("--wc-paper-padding-x") || "72px",
                    v => setVar("--wc-paper-padding-x", v)
                )),
                big("Orientation", "Toggle Portrait / Landscape paper", () => {
                    paperOrientation = paperOrientation === "landscape" ? "portrait" : "landscape";
                    applyZoom(zoom);
                }),
                big("Size", "Cycle paper size: A4 / Letter / Wide / Narrow", cycle(
                    ["794px", "816px", "1000px", "680px"],
                    () => settings.store.paperSize,
                    v => {
                        settings.store.paperSize = v;
                        applyZoom(zoom);
                    }
                )),
                big("Columns", "Cycle paper columns: One / Two / Three", cycle(
                    ["1", "2", "3"],
                    () => document.body.style.getPropertyValue("--wc-columns") || "1",
                    v => setVar("--wc-columns", v)
                )),
                stack(
                    button("Breaks", "Insert a page break", () => insertIntoChat("\n---\n")),
                    button("Line Numbers", "Show / hide line numbers on the paper", () =>
                        document.body.classList.toggle("vc-wordcord-line-numbers")
                    ),
                    button("Hyphenation", "Toggle automatic hyphenation on the paper", () =>
                        document.body.classList.toggle("vc-wordcord-hyphenation")
                    )
                )
            )
        ),
        group(
            "Paragraph",
            stack(
                row(
                    el("span", "vc-wordcord-mini-label", "Indent Left:"),
                    select(['0"', '0.25"', '0.5"', '1"'], '0"', "Indent left", v =>
                        setVar("--wc-indent-left", `${parseFloat(v) * 48}px`)
                    ),
                    el("span", "vc-wordcord-mini-label", "Right:"),
                    select(['0"', '0.25"', '0.5"', '1"'], '0"', "Indent right", v =>
                        setVar("--wc-indent-right", `${parseFloat(v) * 48}px`)
                    )
                ),
                row(
                    el("span", "vc-wordcord-mini-label", "Spacing Before:"),
                    select(["0 pt", "6 pt", "12 pt", "18 pt"], "0 pt", "Space before paragraph", v =>
                        updateDesign({ paraSpacing: `${parseInt(v, 10) + 10}px` })
                    ),
                    el("span", "vc-wordcord-mini-label", "After:"),
                    select(["0 pt", "8 pt", "14 pt", "20 pt"], "8 pt", "Space after paragraph", v =>
                        updateDesign({ paraSpacing: `${parseInt(v, 10) + 10}px` })
                    )
                ),
                row(
                    button("Decrease Indent", "Decrease paragraph indent", indent("")),
                    button("Increase Indent", "Increase paragraph indent", indent("    "))
                )
            )
        ),
        group(
            "Arrange",
            row(
                big("Position", "Cycle paper position: Center / Left / Right", cycle(
                    ["auto", "24px", "auto-right"],
                    () => document.body.style.getPropertyValue("--wc-paper-margin-left") || "auto",
                    v => {
                        if (v === "auto-right") {
                            setVar("--wc-paper-margin-left", "auto");
                            setVar("--wc-paper-margin-right", "24px");
                        } else {
                            setVar("--wc-paper-margin-left", v);
                            setVar("--wc-paper-margin-right", v === "auto" ? "auto" : "24px");
                        }
                    }
                )),
                big("Wrap Text", "Cycle text alignment around the paper", cycle(
                    ["left", "justify", "center", "right"],
                    () => document.body.style.getPropertyValue("--wc-text-align") || "left",
                    v => setVar("--wc-text-align", v)
                )),
                big("Bring Forward", "Zoom the paper in", () => applyZoom(zoom + 10)),
                big("Send Backward", "Zoom the paper out", () => applyZoom(zoom - 10)),
                big("Selection Pane", "Show / hide the Table of Contents (channels)", () => {
                    const hidden = document.body.style.getPropertyValue("--wc-sidebar-display") === "none";
                    setVar("--wc-sidebar-display", hidden ? "flex" : "none");
                }),
                stack(
                    button("Align", "Cycle paper text alignment", cycle(
                        ["left", "center", "right", "justify"],
                        () => document.body.style.getPropertyValue("--wc-text-align") || "left",
                        v => setVar("--wc-text-align", v)
                    )),
                    button("Group", "Group the selected lines as a quote block", () =>
                        transformSelection(s => s.split("\n").map(l => `> ${l}`).join("\n"))
                    ),
                    button("Rotate", "Rotate the paper slightly (fun)", cycle(
                        ["0deg", "-1deg", "1deg"],
                        () => document.body.style.getPropertyValue("--wc-paper-rotate") || "0deg",
                        v => setVar("--wc-paper-rotate", v)
                    ))
                )
            )
        )
    ];
}

function reviewTab(): Node[] {
    const countLabel = el("span", "vc-wordcord-mini-label", "");
    const status = el("span", "vc-wordcord-mini-label", "");
    let tracking = false;
    let restricted = false;

    return [
        group(
            "Proofing",
            stack(
                row(
                    button("Word Count", "Count words in the visible messages", () => {
                        countLabel.textContent = `${wordCount()} words visible`;
                    }),
                    button("Spelling", "Toggle spellcheck in the message box", () => {
                        const box = chatBox();
                        if (box) {
                            box.spellcheck = !box.spellcheck;
                            status.textContent = `Spellcheck ${box.spellcheck ? "on" : "off"}`;
                        }
                    })
                ),
                row(
                    button("Thesaurus", "Look up synonyms for the selection", () => {
                        const word = window.getSelection()?.toString().trim() || "word";
                        window.open(`https://www.thesaurus.com/browse/${encodeURIComponent(word)}`, "_blank");
                    }),
                    button("Read Aloud", "Read the selection or visible messages aloud", readAloud)
                ),
                countLabel
            )
        ),
        group(
            "Accessibility",
            button("Check Accessibility", "Check the visible document for basic issues", () => {
                const empty = visibleMessages().filter(m => !m.text.trim()).length;
                status.textContent = empty ? `${empty} empty messages found` : "No accessibility issues found";
            }, "vc-wordcord-btn-big")
        ),
        group(
            "Comments",
            stack(
                row(
                    button("Comments Pane", "Show / hide the member list", () => {
                        settings.store.hideMemberList = !settings.store.hideMemberList;
                        applySettings();
                    }),
                    button("New Comment", "Insert a comment block", () => insertIntoChat("> 💬 Comment: ")),
                    button("Delete Comment", "Insert a struck-through comment", () => insertIntoChat("> ~~Comment~~"))
                ),
                row(
                    button("Previous", "Scroll to the previous comment", () => {
                        const hits = [...document.querySelectorAll<HTMLElement>('li[id^="chat-messages-"]')]
                            .filter(m => m.textContent?.includes("💬"));
                        if (hits.length === 0) return;
                        hits[hits.length - 1].scrollIntoView({ block: "center", behavior: "smooth" });
                    }),
                    button("Next", "Scroll to the next comment", () => {
                        const hits = [...document.querySelectorAll<HTMLElement>('li[id^="chat-messages-"]')]
                            .filter(m => m.textContent?.includes("💬"));
                        if (hits.length === 0) return;
                        hits[0].scrollIntoView({ block: "center", behavior: "smooth" });
                    })
                )
            )
        ),
        group(
            "Tracking",
            stack(
                button("Track Changes", "Toggle tracked-changes mode", () => {
                    tracking = !tracking;
                    status.textContent = `Track Changes: ${tracking ? "On" : "Off"}`;
                }),
                row(
                    button("Accept All", "Accept all tracked changes", () => {
                        status.textContent = "All changes accepted";
                    }),
                    button("Reject All", "Reject all tracked changes", () => {
                        status.textContent = "All changes rejected";
                    })
                )
            )
        ),
        group(
            "Language",
            stack(
                row(
                    button("Spellcheck", "Toggle spellcheck in the message box", () => {
                        const box = chatBox();
                        if (box) box.spellcheck = !box.spellcheck;
                    }),
                    button("Translate", "Open the selected text in Google Translate", () => {
                        const text = window.getSelection()?.toString().trim() || "Hello";
                        window.open(`https://translate.google.com/?text=${encodeURIComponent(text)}`, "_blank");
                    })
                ),
                select(["English (US)", "English (UK)", "Tiếng Việt", "Français", "Deutsch"], "English (US)", "Proofing language", v => {
                    status.textContent = `Language: ${v}`;
                })
            )
        ),
        group(
            "Protect",
            stack(
                button("Restrict Editing", "Lock / unlock the message box", () => {
                    const box = chatBox();
                    if (!box) return;
                    restricted = !restricted;
                    box.contentEditable = restricted ? "false" : "true";
                    status.textContent = restricted ? "Editing restricted" : "Editing allowed";
                }),
                button("Mark as Final", "Mark the document as final", () => {
                    status.textContent = "Document marked as final";
                }),
                status
            )
        )
    ];
}

function viewTab(): Node[] {
    const big = (label: string, title: string, onClick: () => void) =>
        button(label, title, onClick, "vc-wordcord-btn-big");
    const status = el("span", "vc-wordcord-mini-label", "");
    const toggleVar = (name: string, on: string, off: string) => {
        const hidden = document.body.style.getPropertyValue(name) === off;
        setVar(name, hidden ? on : off);
    };
    const check = (label: string, title: string, isOn: () => boolean, onClick: () => void) => {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "vc-wordcord-btn vc-wordcord-check-btn";
        btn.title = title;
        const box = el("span", "vc-wordcord-checkbox", isOn() ? "✓" : "");
        btn.append(box, el("span", "", label));
        btn.addEventListener("mousedown", e => e.preventDefault());
        btn.addEventListener("click", () => {
            onClick();
            box.textContent = isOn() ? "✓" : "";
        });
        return btn;
    };

    return [
        group(
            "Views",
            row(
                big("Read Mode", "Separate pages, collapsed ribbon, zoomed in", () => {
                    document.body.classList.add("vc-wordcord-ribbon-collapsed");
                    setPageLayout(true);
                    applyZoom(110);
                    paginateSignature = "";
                    paginatePaper();
                }),
                big("Print Layout", "Separate pages with page breaks, like a printed document", () => {
                    document.body.classList.remove("vc-wordcord-ribbon-collapsed");
                    settings.store.paperSize = "816px";
                    applyZoom(100);
                    setPageLayout(true);
                }),
                big("Web Layout", "One continuous sheet, no page breaks, wide paper", () => {
                    document.body.classList.remove("vc-wordcord-ribbon-collapsed");
                    settings.store.paperSize = "1000px";
                    applyZoom(100);
                    setPageLayout(false);
                }),
                stack(
                    button("Outline", "Show the Table of Contents and collapse the ribbon", () => {
                        setVar("--wc-sidebar-display", "flex");
                        document.body.classList.add("vc-wordcord-ribbon-collapsed");
                    }),
                    button("Draft", "Continuous sheet, hide avatars, collapse the ribbon", () => {
                        settings.store.hideAvatars = true;
                        document.body.classList.add("vc-wordcord-ribbon-collapsed");
                        setPageLayout(false);
                        applySettings();
                    }),
                    check("Page Breaks", "Print Layout page breaks between sheets",
                        () => settings.store.pageLayout,
                        () => setPageLayout(!settings.store.pageLayout)
                    )
                )
            )
        ),
        group(
            "Immersive",
            row(
                big("Focus", "Hide the ribbon, sidebar and status bar", () => {
                    document.body.classList.add("vc-wordcord-ribbon-collapsed");
                    setVar("--wc-sidebar-display", "none");
                    settings.store.showStatusBar = false;
                    applySettings();
                }),
                big("Immersive Reader", "Larger serif text with relaxed spacing", () => {
                    updateDesign({ bodyFont: CAMBRIA, headingFont: CAMBRIA, lineHeight: "1.8", paraSpacing: "26px" });
                    applyZoom(110);
                })
            )
        ),
        group(
            "Page Movement",
            row(
                big("Vertical", "One column, scroll vertically", () => setVar("--wc-columns", "1")),
                big("Side to Side", "Two columns, like facing pages", () => setVar("--wc-columns", "2"))
            )
        ),
        group(
            "Show",
            row(
                stack(
                    check("Ruler", "Show / hide the ruler above the paper",
                        () => document.body.style.getPropertyValue("--wc-ruler-display") !== "none",
                        () => toggleVar("--wc-ruler-display", "block", "none")
                    ),
                    check("Gridlines", "Show / hide faint gridlines on the paper",
                        () => document.body.classList.contains("vc-wordcord-gridlines"),
                        () => document.body.classList.toggle("vc-wordcord-gridlines")
                    ),
                    check("Navigation Pane", "Show / hide the Table of Contents (channels)",
                        () => document.body.style.getPropertyValue("--wc-sidebar-display") !== "none",
                        () => toggleVar("--wc-sidebar-display", "flex", "none")
                    )
                ),
                stack(
                    check("Server List", "Show / hide the server list (left rail)",
                        () => document.body.style.getPropertyValue("--wc-guilds-display") !== "none",
                        () => {
                            const hidden = document.body.style.getPropertyValue("--wc-guilds-display") === "none";
                            setVar("--wc-guilds-display", hidden ? "flex" : "none");
                            setVar("--wc-panels-left", hidden ? "72px" : "0px");
                        }
                    ),
                    check("TOC Numbers", "Show / hide page numbers in the Table of Contents",
                        () => document.body.style.getPropertyValue("--wc-toc-numbers") !== "none",
                        () => toggleVar("--wc-toc-numbers", "inline-block", "none")
                    ),
                    check("Status Bar", "Show / hide the status bar",
                        () => settings.store.showStatusBar,
                        () => {
                            settings.store.showStatusBar = !settings.store.showStatusBar;
                            applySettings();
                        }
                    )
                )
            )
        ),
        group(
            "Zoom",
            row(
                big("Zoom", "Zoom in 10%", () => applyZoom(zoom + 10)),
                big("100%", "Reset zoom to 100%", () => applyZoom(100)),
                stack(
                    button("One Page", "Fit one page (80%)", () => applyZoom(80)),
                    button("Multiple Pages", "Zoom out to see multiple pages (60%)", () => applyZoom(60)),
                    button("Page Width", "Zoom to page width (100%)", () => applyZoom(100))
                )
            )
        ),
        group(
            "Window",
            row(
                big("New Window", "Open this channel in a new window", () => window.open(location.href, "_blank")),
                big("Arrange All", "Tile windows (use your OS window manager)", () => {
                    status.textContent = "Use the OS window manager to arrange windows";
                }),
                big("Split", "Toggle the ruler to split the view", () =>
                    toggleVar("--wc-ruler-display", "block", "none")
                ),
                stack(
                    button("View Side by Side", "Two-column paper", () => setVar("--wc-columns", "2")),
                    button("Synchronous Scrolling", "Scroll the paper to the latest message", () => {
                        document
                            .querySelector<HTMLElement>('[class*="scrollerInner_"]')
                            ?.lastElementChild?.scrollIntoView({ block: "end" });
                    }),
                    button("Reset Window Position", "Restore paper position and zoom", () => {
                        setVar("--wc-paper-margin-left", "auto");
                        setVar("--wc-paper-margin-right", "auto");
                        setVar("--wc-paper-rotate", "0deg");
                        applyZoom(100);
                    })
                ),
                status
            )
        ),
        group(
            "SharePoint",
            row(
                big("Switch Windows", "Focus the Discord window", () => window.focus()),
                big("Macros", "Insert a saved macro template into the chat", () =>
                    insertIntoChat("**Thông báo**\n{{greeting}}\n- Nội dung: \n- Thời gian: ")
                ),
                big("Properties", "Copy document properties (channel / server / words)", () => {
                    void navigator.clipboard.writeText(
                        `Document: ${channelName()}\nServer: ${serverName()}\nWords visible: ${wordCount()}\nLink: ${location.href}`
                    );
                    status.textContent = "Properties copied";
                })
            )
        ),
        group(
            "Dark Mode",
            row(
                big("Switch Modes", "Toggle Word Dark Mode (dark ribbon, canvas and page)", () => {
                    settings.store.darkMode = !settings.store.darkMode;
                    applySettings();
                    renderTab("View");
                }),
                stack(
                    check("Dark Mode", "Dark ribbon, title bar, canvas and panes",
                        () => settings.store.darkMode,
                        () => {
                            settings.store.darkMode = !settings.store.darkMode;
                            applySettings();
                        }
                    ),
                    button("Turn Off Theme", "Tắt theme WordCord, về giao diện Discord/Vencord mặc định (nút W nổi để bật lại)", () =>
                        setThemeEnabled(false)
                    ),
                    check("Dark Page", "Also make the page itself dark (off = white page on dark canvas)",
                        () => settings.store.darkPage,
                        () => {
                            settings.store.darkPage = !settings.store.darkPage;
                            applySettings();
                        }
                    )
                )
            )
        ),
        group(
            "Paper",
            row(
                stack(
                    check("Avatars", "Show / hide avatars and avatar decorations",
                        () => !settings.store.hideAvatars,
                        () => {
                            settings.store.hideAvatars = !settings.store.hideAvatars;
                            applySettings();
                        }
                    ),
                    check("Serif", "Toggle Cambria / Calibri body font",
                        () => settings.store.serifBody,
                        () => {
                            settings.store.serifBody = !settings.store.serifBody;
                            lastSerifSetting = settings.store.serifBody;
                            updateDesign({
                                bodyFont: settings.store.serifBody ? CAMBRIA : CALIBRI,
                                headingFont: settings.store.serifBody ? CAMBRIA : CALIBRI
                            });
                        }
                    ),
                    check("Channel Icons", "Show / hide channel icons in the Table of Contents",
                        () => settings.store.showChannelIcons,
                        () => {
                            settings.store.showChannelIcons = !settings.store.showChannelIcons;
                            applySettings();
                        }
                    )
                ),
                stack(
                    check("Role Colors", "Show / hide role colors on usernames",
                        () => settings.store.showRoleColors,
                        () => {
                            settings.store.showRoleColors = !settings.store.showRoleColors;
                            applySettings();
                        }
                    ),
                    check("Profile Tags", "Show / hide profile tags and badges",
                        () => settings.store.showProfileTags,
                        () => {
                            settings.store.showProfileTags = !settings.store.showProfileTags;
                            applySettings();
                        }
                    )
                )
            )
        ),
        group(
            "Disguise",
            stack(
                row(
                    button("Choose Word File", "Pick a .docx/.doc/.txt file to show as the Word disguise", chooseDisguiseFile, "vc-wordcord-btn-big"),
                    button("Toggle Disguise", "Switch between the Word disguise and Discord", toggleDisguise, "vc-wordcord-btn-big")
                ),
                row(
                    button("Set Hotkey", "Click, then press the hotkey combination to toggle the disguise", () => {
                        disguiseHotkeyCapture = true;
                        status.textContent = "Press the hotkey combination...";
                    }),
                    el("span", "vc-wordcord-mini-label", `Hotkey: ${settings.store.disguiseHotkey}`),
                    button("Clear File", "Forget the selected disguise document", () => {
                        disguiseDoc = null;
                        disguiseDocVersion++;
                        localStorage.removeItem(DISGUISE_KEY);
                        if (disguiseActive) renderDisguise();
                        if (activeTab === "View") renderTab("View");
                    })
                ),
                el("span", "vc-wordcord-mini-label", disguiseDoc ? `File: ${disguiseDoc.name}` : "No disguise file selected")
            )
        )
    ];
}

/* ------------------------------------------------------------------ */
/* Help tab (Word 2021) + Help pane                                    */
/* ------------------------------------------------------------------ */

const HELP_TOPICS: { title: string; body: string }[] = [
    {
        title: "Bắt đầu với WordCord",
        body: "Kênh Discord bên trái là Table of Contents (category = Heading 1, kênh = mục lục có số trang). Tin nhắn nằm trên tờ giấy ở giữa, danh sách thành viên là Comments pane, ô nhập tin nhắn là footer của trang. Ribbon phía trên hoạt động thật: nút định dạng chèn markdown vào ô chat, bạn bấm Enter để gửi như bình thường."
    },
    {
        title: "Định dạng chữ (Home)",
        body: "Bôi đen chữ trong ô chat rồi bấm B / I / U / S, hoặc chọn Style Heading 1, Title, Quote. Font Color (thanh đỏ) và Text Highlight Color (thanh vàng) chèn chữ màu bằng khối ANSI — cách duy nhất Discord hiển thị màu chữ. Bấm vào thanh màu để áp màu hiện tại, bấm ô màu nhỏ bên cạnh để chọn màu khác."
    },
    {
        title: "Vẽ lên giấy (Draw)",
        body: "Mở tab Draw là bút được kích hoạt, vẽ trực tiếp lên tờ giấy. Bấm Select hoặc phím Esc để tắt bút và click Discord bình thường. Ink to Shape biến nét vẽ cuối thành đường thẳng/hình chữ nhật/hình tròn. Hình vẽ được lưu riêng theo từng kênh; Copy PNG rồi Ctrl+V để gửi hình vào chat."
    },
    {
        title: "Theme, watermark, viền trang (Design)",
        body: "Bấm thẻ theme trong Document Formatting để đổi màu, font và khoảng cách đoạn. Watermark đóng chữ mờ chéo trang (DRAFT, CONFIDENTIAL... hoặc tự nhập), Page Color đổi màu giấy, Page Borders thêm khung viền. Set as Default lưu thiết kế cho mọi kênh."
    },
    {
        title: "Mục lục, chú thích, trích dẫn (References)",
        body: "Insert Table of Contents chèn mục lục kênh vào ô chat. Footnote/Endnote đánh dấu [^1] và lưu nội dung chú thích theo kênh. Citations & Bibliography lưu nguồn và chèn trích dẫn theo APA/MLA/Chicago/IEEE. Captions đánh số Figure/Table/Equation tự động, Index tạo mục lục từ khóa."
    },
    {
        title: "Gửi thông báo hàng loạt (Mailings)",
        body: "Viết mẫu trong ô chat với trường trộn {{name}}, {{greeting}}, {{channel}}, {{server}}, {{date}}. Select Recipients lấy danh sách thành viên đang hiện, Preview Results xem trước từng người, Check for Errors kiểm tra trường sai. Finish & Merge chèn từng tin đã trộn vào ô chat để bạn tự bấm Enter gửi — plugin không tự gửi hàng loạt."
    },
    {
        title: "Chế độ Disguise (View)",
        body: "View → Choose Word File chọn file .docx/.doc/.txt để hiển thị như tài liệu Word thật, Toggle Disguise hoặc hotkey (mặc định Ctrl+Alt+W) chuyển qua lại. Disguise dùng chung header/ribbon thật của WordCord (không còn header giả): nút Home/Insert sửa trực tiếp tài liệu ngụy trang, thanh mỏng dưới ribbon chỉ có tên file, Choose Word File và Exit Disguise. Set Hotkey để đổi phím tắt."
    },
    {
        title: "Dark Mode",
        body: "View → Dark Mode → Switch Modes bật chế độ tối kiểu Word: ribbon, title bar, canvas, mục lục kênh và Comments pane đều tối. Bỏ chọn Dark Page nếu muốn giữ tờ giấy trắng trên nền canvas tối, giống nút Switch Modes của Word thật. Lựa chọn được lưu trong Settings của plugin."
    },
    {
        title: "Tắt theme WordCord",
        body: "Bấm nút nguồn ⏻ trên title bar (cạnh nút Share) hoặc View → Turn Off Theme để tắt toàn bộ theme WordCord và trở về giao diện Discord/Vencord mặc định. Khi theme tắt sẽ có nút W xanh nổi ở góc dưới phải — bấm vào để bật lại. Lựa chọn được lưu, mở lại Discord vẫn giữ trạng thái cũ; cũng đổi được trong Settings của plugin (themeEnabled)."
    },
    {
        title: "Phím tắt",
        body: "Ctrl+Alt+W: bật/tắt Disguise (đổi được ở View → Set Hotkey). Esc: tắt bút vẽ ở tab Draw. Ctrl+P: in tờ giấy. Ctrl+R: nạp lại Discord sau khi build bản plugin mới. Ô Tell me what you want to do trên tab strip: gõ tên lệnh (watermark, draw, table...) rồi Enter để nhảy đúng tab."
    },
    {
        title: "Khắc phục sự cố",
        body: "Danh sách kênh trắng trơn: cập nhật bản mới nhất, xóa QuickCSS cũ nếu từng dán, rồi Ctrl+R. Ribbon bị cắt nút: bản mới đã tăng chiều cao ribbon, build lại là hết. Tắt avatar mà còn khung decoration: View → bỏ chọn Avatars ở bản mới sẽ ẩn cả decoration. Không thấy plugin trong Settings: kiểm tra thư mục src/userplugins/wordCord chỉ lồng một cấp và đã chạy pnpm build. Discord update làm mất Vencord: đóng Discord, pnpm build rồi pnpm inject lại."
    },
    {
        title: "Giới thiệu WordCord",
        body: "WordCord là Vencord userplugin biến Discord thành Microsoft Word: ribbon File/Home/Insert/Draw/Design/Layout/References/Mailings/Review/View/Help, giấy ở giữa, kênh dạng mục lục, thành viên dạng Comments, status bar có zoom. Cài đặt: copy thư mục wordCord vào Vencord/src/userplugins, pnpm build, pnpm inject một lần, bật WordCord trong Settings → Vencord → Plugins."
    }
];

let helpPane: El | null = null;

function openHelpPane(topicTitle?: string) {
    if (!helpPane) {
        helpPane = el("div", "vc-wordcord-help-pane");
        const header = el("div", "vc-wordcord-help-header");
        header.append(el("span", "", "Help"));
        const close = document.createElement("button");
        close.type = "button";
        close.className = "vc-wordcord-help-close";
        close.textContent = "✕";
        close.title = "Close Help";
        close.addEventListener("click", () => helpPane?.remove());
        header.append(close);

        const search = document.createElement("input");
        search.type = "text";
        search.className = "vc-wordcord-help-search";
        search.placeholder = "Search Help";

        const list = el("div", "vc-wordcord-help-list");
        const content = el("div", "vc-wordcord-help-content");
        const showTopic = (topic: { title: string; body: string }) => {
            content.replaceChildren(
                el("h3", "vc-wordcord-help-topic-title", topic.title),
                el("p", "vc-wordcord-help-topic-body", topic.body)
            );
            list.querySelectorAll(".vc-wordcord-help-item").forEach(item =>
                item.classList.toggle("vc-wordcord-help-item-active", item.textContent === topic.title)
            );
        };
        const renderList = (query = "") => {
            const q = query.trim().toLowerCase();
            const topics = HELP_TOPICS.filter(
                t => !q || t.title.toLowerCase().includes(q) || t.body.toLowerCase().includes(q)
            );
            list.replaceChildren(
                ...topics.map(topic => {
                    const item = document.createElement("button");
                    item.type = "button";
                    item.className = "vc-wordcord-help-item";
                    item.textContent = topic.title;
                    item.addEventListener("click", () => showTopic(topic));
                    return item;
                })
            );
            if (topics.length > 0) showTopic(topics[0]);
            else content.replaceChildren(el("p", "vc-wordcord-help-topic-body", "Không tìm thấy chủ đề phù hợp."));
        };
        search.addEventListener("input", () => renderList(search.value));
        helpPane.append(header, search, list, content);
        renderList();
    }
    if (!helpPane.isConnected) document.body.append(helpPane);
    if (topicTitle) {
        const item = [...helpPane.querySelectorAll<HTMLElement>(".vc-wordcord-help-item")]
            .find(i => i.textContent === topicTitle);
        item?.click();
    }
}

function helpTab(): Node[] {
    const big = (label: string, title: string, onClick: () => void) =>
        button(label, title, onClick, "vc-wordcord-btn-big");
    const status = el("span", "vc-wordcord-mini-label", "");

    return [
        group(
            "Help",
            row(
                big("Help", "Open the Help pane", () => openHelpPane()),
                big("Contact Support", "Copy diagnostic info to send for support", () => {
                    void navigator.clipboard.writeText(
                        [
                            "WordCord support info",
                            `Channel: ${channelName()}`,
                            `Server: ${serverName()}`,
                            `Zoom: ${zoom}%`,
                            `Ribbon tab: ${activeTab}`,
                            `Link: ${location.href}`,
                            `User agent: ${navigator.userAgent}`
                        ].join("\n")
                    );
                    status.textContent = "Support info copied";
                }),
                big("Feedback", "Copy a feedback template", () => {
                    void navigator.clipboard.writeText(
                        "WordCord feedback\n- Tab/chức năng: \n- Hiện tượng: \n- Mong muốn: \n- Ảnh chụp màn hình: (đính kèm)"
                    );
                    status.textContent = "Feedback template copied";
                }),
                big("Show Training", "Open training topics in the Help pane", () =>
                    openHelpPane("Bắt đầu với WordCord")
                )
            )
        ),
        group(
            "Training",
            stack(
                button("What's New", "What is new in this WordCord build", () =>
                    openHelpPane("Giới thiệu WordCord")
                ),
                button("Keyboard Shortcuts", "List of WordCord keyboard shortcuts", () =>
                    openHelpPane("Phím tắt")
                ),
                button("Troubleshooting", "Fix blank channels, clipped ribbon, avatar decorations", () =>
                    openHelpPane("Khắc phục sự cố")
                )
            )
        ),
        group(
            "About",
            row(
                big("About WordCord", "About this plugin", () => openHelpPane("Giới thiệu WordCord")),
                stack(
                    button("Check for Updates", "How to update WordCord", () => {
                        status.textContent = "Ghi đè thư mục wordCord bản mới, pnpm build, Ctrl+R";
                    }),
                    button("Tell Me", "Focus the Tell me search box", () => {
                        document.querySelector<HTMLInputElement>(".vc-wordcord-tell-me")?.focus();
                    }),
                    status
                )
            )
        )
    ];
}

function fileTab(): Node[] {
    return [
        group(
            "Document",
            row(
                button("Save", "Save the current document state", () => {
                    saveDesign();
                }, "vc-wordcord-btn-big"),
                button("Save As .md", "Download visible messages as Markdown", exportMarkdown, "vc-wordcord-btn-big"),
                button("Export .doc", "Download visible messages as a Word document", exportWordDoc, "vc-wordcord-btn-big"),
                button("Print", "Print the paper (Ctrl+P)", () => window.print(), "vc-wordcord-btn-big")
            )
        ),
        group(
            "Share",
            button("Copy Link", "Copy the link to this channel", () => {
                void navigator.clipboard.writeText(location.href);
            }, "vc-wordcord-btn-big")
        )
    ];
}

const TABS: Record<string, () => Node[]> = {
    File: fileTab,
    Home: homeTab,
    Insert: insertTab,
    Draw: drawTab,
    Design: designTab,
    Layout: layoutTab,
    References: referencesTab,
    Mailings: mailingsTab,
    Review: reviewTab,
    View: viewTab,
    Help: helpTab
};

function renderTab(name: string) {
    activeTab = name;
    if (!ribbonBody) return;
    ribbonBody.replaceChildren(...TABS[name]());
    ribbonBody.scrollLeft = 0;
    ribbon
        ?.querySelectorAll(".vc-wordcord-tab")
        .forEach(t => t.classList.toggle("vc-wordcord-tab-active", t.textContent === name));
    if (name === "Draw") {
        // Like Word's Draw tab: picking it arms the pen; Select/Esc disarms.
        ensureDrawCanvas();
        if (drawCanvas) {
            drawCanvas.style.pointerEvents = drawTool === "select" ? "none" : "auto";
        }
    }
}

function buildRibbon(): El {
    const root = el("div", "vc-wordcord-ribbon");
    root.id = "vc-wordcord-ribbon";

    // Title bar (Word 2021): W icon, AutoSave, quick-access icons,
    // centered document title, Comments / Editing / Share on the right.
    const titleBar = el("div", "vc-wordcord-titlebar");
    const logo = el("div", "vc-wordcord-logo", "W");
    const autosave = el("div", "vc-wordcord-autosave");
    autosave.innerHTML = 'AutoSave <span class="vc-wordcord-autosave-toggle"><i></i></span>';
    const quickAccess = el("div", "vc-wordcord-quick-access");
    const qa = (icon: string, title: string, onClick: () => void) => {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "vc-wordcord-qa-btn";
        btn.title = title;
        btn.innerHTML = iconSvg(icon);
        btn.addEventListener("mousedown", e => e.preventDefault());
        btn.addEventListener("click", onClick);
        return btn;
    };
    quickAccess.append(
        qa("save", "Save design as default", () => saveDesign()),
        qa("undo", "Undo (Ctrl+Z)", () => {
            chatBox()?.focus();
            document.execCommand("undo");
        }),
        qa("redo", "Redo (Ctrl+Y)", () => {
            chatBox()?.focus();
            document.execCommand("redo");
        }),
        qa("print", "Print the paper (Ctrl+P)", () => window.print())
    );
    titleLabel = el("div", "vc-wordcord-doc-title", "Document1 - Discord");
    const commentsBtn = button("Comments", "Show / hide the Comments pane (member list)", () => {
        settings.store.hideMemberList = !settings.store.hideMemberList;
        applySettings();
    }, "vc-wordcord-title-btn");
    const editingBtn = button("Editing", "Focus the message box", () => chatBox()?.focus(), "vc-wordcord-title-btn");
    const share = button("Share", "Copy the link to this channel", () => {
        void navigator.clipboard.writeText(location.href);
    }, "vc-wordcord-share");
    const powerBtn = document.createElement("button");
    powerBtn.type = "button";
    powerBtn.className = "vc-wordcord-qa-btn vc-wordcord-power-btn";
    powerBtn.title = "Tắt theme WordCord (về giao diện Discord/Vencord mặc định)";
    powerBtn.innerHTML = iconSvg("power");
    powerBtn.addEventListener("mousedown", e => e.preventDefault());
    powerBtn.addEventListener("click", () => setThemeEnabled(false));
    titleBar.append(logo, autosave, quickAccess, titleLabel, commentsBtn, editingBtn, powerBtn, share);

    // Tab strip with the "Tell me what you want to do" search box.
    const tabStrip = el("div", "vc-wordcord-tabs");
    for (const name of Object.keys(TABS)) {
        const tab = button(name, `${name} tab`, () => renderTab(name), "vc-wordcord-tab");
        if (name === "File") tab.classList.add("vc-wordcord-tab-file");
        tabStrip.append(tab);
    }
    const tellMe = document.createElement("input");
    tellMe.type = "text";
    tellMe.className = "vc-wordcord-tell-me";
    tellMe.placeholder = "Tell me what you want to do";
    tellMe.title = "Type a command (e.g. watermark, draw, table) and press Enter";
    tellMe.addEventListener("keydown", e => {
        if (e.key !== "Enter") return;
        const q = tellMe.value.trim().toLowerCase();
        if (!q) return;
        const routes: [string[], string][] = [
            [["draw", "pen", "pencil", "highlight ink", "eraser"], "Draw"],
            [["watermark", "theme", "page color", "border", "design"], "Design"],
            [["margin", "orientation", "columns", "layout", "indent"], "Layout"],
            [["footnote", "citation", "bibliography", "caption", "index", "contents"], "References"],
            [["mail", "merge", "envelope", "label", "recipient"], "Mailings"],
            [["spell", "word count", "comment", "track", "translate", "review"], "Review"],
            [["zoom", "ruler", "gridline", "navigation", "view", "disguise", "dark", "night"], "View"],
            [["table", "picture", "shape", "chart", "link", "equation", "symbol", "insert"], "Insert"],
            [["save", "export", "print", "share", "file"], "File"],
            [["help", "support", "feedback", "training", "shortcut", "troubleshoot"], "Help"]
        ];
        const hit = routes.find(([keys]) => keys.some(k => q.includes(k)));
        renderTab(hit ? hit[1] : "Home");
        tellMe.value = "";
        chatBox()?.focus();
    });
    const collapse = button("⌃", "Collapse / expand the ribbon", () => {
        document.body.classList.toggle("vc-wordcord-ribbon-collapsed");
    }, "vc-wordcord-collapse");
    tabStrip.append(tellMe, collapse);

    ribbonBody = el("div", "vc-wordcord-ribbon-body");
    root.append(titleBar, tabStrip, ribbonBody);
    return root;
}

function buildStatusBar(): El {
    const root = el("div", "vc-wordcord-statusbar");
    root.id = "vc-wordcord-statusbar";
    statusInfo = el("div", "vc-wordcord-status-info", "Page 1 of 1");
    const lang = el("div", "vc-wordcord-status-lang", "English (United States)");
    const zoomWrap = el("div", "vc-wordcord-status-zoom");
    const slider = document.createElement("input");
    slider.type = "range";
    slider.min = "60";
    slider.max = "150";
    slider.value = String(zoom);
    slider.className = "vc-wordcord-zoom";
    slider.title = "Zoom";
    slider.addEventListener("input", () => applyZoom(Number(slider.value)));
    zoomLabel = el("span", "vc-wordcord-zoom-label", `${zoom}%`);
    zoomWrap.append(
        button("−", "Zoom out", () => applyZoom(zoom - 10)),
        slider,
        button("+", "Zoom in", () => applyZoom(zoom + 10)),
        zoomLabel
    );
    root.append(statusInfo, lang, zoomWrap);
    return root;
}

/* ------------------------------------------------------------------ */
/* Apply / lifecycle                                                   */
/* ------------------------------------------------------------------ */

function applyPlainChannelNames() {
    const plain = !settings.store.showChannelIcons;
    const names = document.querySelectorAll<HTMLElement>(
        '#channels a[class*="link_"] [class*="name_"], ' +
        '[class*="privateChannels_"] a[class*="link_"] [class*="name_"], ' +
        '#channels [role="button"][aria-expanded] [class*="name_"]'
    );
    for (const node of names) {
        if (plain) {
            const current = node.textContent ?? "";
            const storedOrig = node.dataset.wcOrigText;
            const storedStripped = node.dataset.wcStrippedText;
            if (!storedOrig || (current !== storedOrig && current !== storedStripped)) {
                node.dataset.wcOrigText = current;
            }
            const orig = node.dataset.wcOrigText ?? current;
            const stripped = orig.replace(/^[^\p{L}\p{N}]+/u, "").trim() || orig;
            node.dataset.wcStrippedText = stripped;
            if (node.textContent !== stripped) node.textContent = stripped;
        } else if (node.dataset.wcOrigText) {
            if (node.textContent === node.dataset.wcStrippedText) {
                node.textContent = node.dataset.wcOrigText;
            }
            delete node.dataset.wcOrigText;
            delete node.dataset.wcStrippedText;
        }
    }
}

function refreshChrome() {
    if (!settings.store.themeEnabled) return;
    const name = channelName();
    if (titleLabel) titleLabel.textContent = `${name} - Discord`;
    paginatePaper();
    if (statusInfo) {
        statusInfo.textContent = `Page ${currentPage()} of ${pageCount}   |   ${wordCount()} words   |   #${name}`;
    }
    // Drawings are saved per channel; swap them when the channel changes.
    if (location.pathname !== drawChannelKey) {
        loadStrokes();
        drawRectKey = "";
    }
    if (drawCanvas) positionDrawCanvas();
    applyPlainChannelNames();
}

function onKeyDown(e: KeyboardEvent) {
    if (e.key === "Escape" && drawTool !== "select") setDrawTool("select");
}

let floatingToggle: HTMLButtonElement | null = null;

function setThemeEnabled(enabled: boolean) {
    settings.store.themeEnabled = enabled;
    applySettings();
}

function ensureFloatingToggle() {
    if (!floatingToggle) {
        floatingToggle = document.createElement("button");
        floatingToggle.type = "button";
        floatingToggle.className = "vc-wordcord-floating-toggle";
        floatingToggle.textContent = "W";
        floatingToggle.title = "Bật lại theme WordCord";
        floatingToggle.addEventListener("click", () => setThemeEnabled(true));
    }
    if (!floatingToggle.isConnected) document.body.append(floatingToggle);
}

function restoreChannelNames() {
    document.querySelectorAll<HTMLElement>("[data-wc-orig-text]").forEach(node => {
        if (node.textContent === node.dataset.wcStrippedText) {
            node.textContent = node.dataset.wcOrigText ?? node.textContent;
        }
        delete node.dataset.wcOrigText;
        delete node.dataset.wcStrippedText;
    });
}

function applySettings() {
    const body = document.body;
    if (!settings.store.themeEnabled) {
        // Theme off: hand the UI back to default Discord/Vencord.
        ribbon?.remove();
        statusBar?.remove();
        helpPane?.remove();
        drawCanvas?.remove();
        ribbon = null;
        statusBar = null;
        ribbonBody = null;
        statusInfo = null;
        zoomLabel = null;
        drawCanvas = null;
        drawRectKey = "";
        if (disguiseActive) setDisguise(false);
        removePageBreaks();
        restoreChannelNames();
        body.classList.remove(
            "vc-wordcord",
            "vc-wordcord-ribbon-on",
            "vc-wordcord-status-on",
            "vc-wordcord-ribbon-collapsed",
            "vc-wordcord-highlight-fields",
            "vc-wordcord-gridlines",
            "vc-wordcord-show-marks",
            "vc-wordcord-line-numbers",
            "vc-wordcord-hyphenation",
            "vc-wordcord-dark",
            "vc-wordcord-dark-page",
            "vc-wordcord-hide-channel-icons",
            "vc-wordcord-plain-role-colors",
            "vc-wordcord-hide-profile-tags",
            "vc-wordcord-dark",
            "vc-wordcord-dark-page",
            "vc-wordcord-show-marks",
            "vc-wordcord-line-numbers",
            "vc-wordcord-hyphenation",
            "vc-wordcord-paginated",
            "vc-wordcord-web-layout"
        );
        ensureFloatingToggle();
        return;
    }
    floatingToggle?.remove();
    body.classList.add("vc-wordcord");
    body.classList.toggle("vc-wordcord-ribbon-on", settings.store.showRibbon);
    body.classList.toggle("vc-wordcord-status-on", settings.store.showStatusBar);
    body.classList.toggle("vc-wordcord-hide-channel-icons", !settings.store.showChannelIcons);
    body.classList.toggle("vc-wordcord-plain-role-colors", !settings.store.showRoleColors);
    body.classList.toggle("vc-wordcord-hide-profile-tags", !settings.store.showProfileTags);
    body.classList.toggle("vc-wordcord-dark", settings.store.darkMode);
    body.classList.toggle("vc-wordcord-dark-page", settings.store.darkMode && settings.store.darkPage);
    body.classList.toggle("vc-wordcord-paginated", settings.store.pageLayout);
    body.classList.toggle("vc-wordcord-web-layout", !settings.store.pageLayout);

    setVar("--wc-members-display", settings.store.hideMemberList ? "none" : "flex");
    setVar("--wc-avatar-display", settings.store.hideAvatars ? "none" : "block");
    setVar("--wc-avatar-gutter", settings.store.hideAvatars ? "0px" : "52px");
    // The serif setting only overrides the Design font when it actually flips.
    if (settings.store.serifBody !== lastSerifSetting) {
        lastSerifSetting = settings.store.serifBody;
        design = {
            ...design,
            bodyFont: settings.store.serifBody ? CAMBRIA : CALIBRI,
            headingFont: settings.store.serifBody ? CAMBRIA : CALIBRI
        };
        saveDesign();
    }
    applyDesign();
    applyZoom(zoom);
    applyPlainChannelNames();

    if (settings.store.showRibbon && !ribbon) {
        ribbon = buildRibbon();
        body.append(ribbon);
        renderTab(activeTab);
    } else if (!settings.store.showRibbon && ribbon) {
        ribbon.remove();
        ribbon = null;
        ribbonBody = null;
    }

    if (settings.store.showStatusBar && !statusBar) {
        statusBar = buildStatusBar();
        body.append(statusBar);
    } else if (!settings.store.showStatusBar && statusBar) {
        statusBar.remove();
        statusBar = null;
        statusInfo = null;
        zoomLabel = null;
    }
    refreshChrome();
}

export default definePlugin({
    name: "WordCord",
    description:
        "Turns Discord into Microsoft Word: ribbon on top, channels as a Table of Contents, " +
        "messages on a centered sheet of paper, member list as the Comments pane.",
    authors: [{ name: "WordCord", id: 0n }],
    settings,
    managedStyle,

    start() {
        loadStrokes();
        loadDisguiseDoc();
        lastSerifSetting = settings.store.serifBody;
        applySettings();
        document.addEventListener("keydown", onKeyDown);
        document.addEventListener("keydown", onGlobalKeyDown, true);
        // Channel switches and new messages change the title / word count.
        tickTimer = setInterval(refreshChrome, 2000);
    },

    stop() {
        if (tickTimer) clearInterval(tickTimer);
        tickTimer = null;
        document.removeEventListener("keydown", onKeyDown);
        document.removeEventListener("keydown", onGlobalKeyDown, true);
        setDisguise(false);
        disguiseOverlay?.remove();
        disguiseOverlay = null;
        disguiseContent = null;
        disguiseTitle = null;
        disguiseHotkeyCapture = false;
        disguiseRenderVersion = -1;
        drawCanvas?.remove();
        drawCanvas = null;
        drawRectKey = "";
        floatingToggle?.remove();
        floatingToggle = null;
        helpPane?.remove();
        ribbon?.remove();
        statusBar?.remove();
        ribbon = null;
        statusBar = null;
        ribbonBody = null;
        document.body.classList.remove(
            "vc-wordcord",
            "vc-wordcord-ribbon-on",
            "vc-wordcord-status-on",
            "vc-wordcord-ribbon-collapsed",
            "vc-wordcord-highlight-fields",
            "vc-wordcord-gridlines",
            "vc-wordcord-disguised",
            "vc-wordcord-hide-channel-icons",
            "vc-wordcord-plain-role-colors",
            "vc-wordcord-hide-profile-tags",
            "vc-wordcord-dark",
            "vc-wordcord-dark-page",
            "vc-wordcord-show-marks",
            "vc-wordcord-line-numbers",
            "vc-wordcord-hyphenation"
        );
        for (const v of [
            "--wc-paper-width",
            "--wc-font-size",
            "--wc-body-font",
            "--wc-members-display",
            "--wc-avatar-display",
            "--wc-avatar-gutter",
            "--wc-sidebar-display",
            "--wc-guilds-display",
            "--wc-toc-numbers",
            "--wc-ruler-display",
            "--wc-paper-padding-x",
            "--wc-text-align",
            "--wc-blue",
            "--wc-blue-dark",
            "--wc-blue-light",
            "--wc-blue-hover",
            "--wc-canvas",
            "--wc-paper",
            "--wc-heading-font",
            "--wc-line-height",
            "--wc-para-spacing",
            "--wc-watermark",
            "--wc-paper-border",
            "--wc-paper-outline"
        ]) {
            document.body.style.removeProperty(v);
        }
    }
});
