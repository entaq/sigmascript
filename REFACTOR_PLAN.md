# SigmaScript Frontend Refactor Plan

> **Recommended Order of Operations:**
> 1. **Firebase Phase 1** (`FIREBASE_MIGRATION_PLAN.md`) — replaces the 5,400-line `appsscript/Code.gs` monolith with clean modular Vercel API routes (`/api/cloud` + `api/_lib/handlers/*.js`) while only changing 1 line in `index.html`.
> 2. **This Frontend Refactor** (`REFACTOR_PLAN.md`) — splits the 21,025-line `index.html` into clean ES modules + compiled Tailwind CSS + automated unit tests.
> 3. **Firebase Phase 2** — plugs real-time Firestore/RTDB listeners & Firebase Storage straight into the clean, refactored `src/social/` and `src/editor/` modules.

---

## 1. Current State Snapshot (Post-Commit `46bd197`)

- **Already completed:** All 16 inline base64 images (15 unique assets) have been extracted into `assets/images/`, shrinking `index.html` from **2.01 MB → 1.22 MB** (-39.3%).
- **Remaining monolith:** `index.html` is **21,025 lines (1.22 MB)** containing:
  - `L46`: Runtime Tailwind CDN (`cdn.tailwindcss.com/3.4.17`) — adds unnecessary runtime JS compilation on every page load.
  - `L50–L467` (~418 lines): Inline `<style>` rules (`.indie-btn`, `.imsg-*`, `.doc-card`, animations, custom scrollbars).
  - `L468–L2670` (~2,203 lines): All 6 views (`home`, `coder`, `editor`, `howto`, `backstory`, `admin`) and 18+ modals in one HTML block.
  - `L2671–L21024` (~18,354 lines): One giant inline `<script>` sharing implicit global variables across 18 feature areas:

| Source Lines in `index.html` | Size | Feature Area |
| :--- | ---: | :--- |
| `L2688–L2703` | 1.7 KB | Home Screen Code Wall |
| `L2704–L2840` | 14.7 KB | Static Asset Loaders, `MEME_TABLE_CELLS`, Shop State |
| `L2841–L3135` | 13.8 KB | Achievements Engine & Shop Helpers |
| `L3136–L4243` | 63.0 KB | 50 Procedural Backgrounds, Deco Atlas, Shop UI |
| `L4244–L4476` | 9.5 KB | Draw Your Own Icon Studio |
| `L4477–L4732` | 105.0 KB | Meme Table Picker + Core Dungeon Levels Data |
| `L4733–L4935` | 9.1 KB | SigmaScript Compiler (`compileSigmaScript`) |
| `L4936–L6886` | 91.1 KB | Game State, Physics, Combat, Bosses, 68+ Floors |
| `L6887–L7943` | 43.7 KB | Dungeon Canvas Renderer (POV Camera, Mini-Map, 42 Block Designs) |
| `L7944–L8303` | 14.4 KB | View Routing, Session Persistence, Render Loop |
| `L8304–L8448` | 5.4 KB | Infinite Editor Bootstrapping & Image Helpers |
| `L8449–L13376` | 239.6 KB | Cloud Sync Client, Infinite Editor Canvas/Tools, Player Levels, Account Save/Load |
| `L13377–L15420` | 109.7 KB | Admin Panel (Users, Levels, Deleted Restore, Locks, Bans, Roles) |
| `L15421–L18210` | 144.2 KB | Chat UI, Conversations, Search Players, Group Chats |
| `L18211–L19413` | 60.1 KB | Admin Group Chats Tab, Apple Emoji Catalog, Voice Recorder, Chat Copy/Paste/Upload |
| `L19414–L20034` | 32.4 KB | Persistent Chat & Activity Notifications + Ultimate Admin Chat Monitor |
| `L20035–L20577` | 25.9 KB | Live Collab Engine (Shared Editing, 3s Tile Labels, My/Admin Collabs) |
| `L20578–L21024` | 20.8 KB | GD-Style Stats / Leaderboard Modal (5 Tabs) |

---

## 2. Core Architectural Choices

1. **Vite + Vanilla ES Modules (NOT a React/Vue rewrite):**
   - SigmaScript is heavily canvas-driven (Dungeon Renderer, Infinite Editor, Icon Studio, Background/Meme previews) with direct DOM refs.
   - Staying on **Vanilla ES Modules bundled by Vite** preserves 100% of frame-rate performance, avoids a risky full UI rewrite, and lets us peel off **one module at a time** while keeping the app 100% working after every commit.
2. **Compiled Tailwind CSS (remove `cdn.tailwindcss.com`):**
   - Replace the runtime Tailwind CDN script with build-time Tailwind CSS via Vite/PostCSS. Only used utility classes ship in a tiny minified CSS bundle — much faster first paint and zero FOUC.
3. **Shared State Module (`src/state/store.js`) instead of implicit globals:**
   - Centralize `state`, `accountState`, `shopState`, `achState`, `edState`, `chatPanes`, `adminState`, `notifState`, `collabState` with explicit imports/exports so circular dependencies and accidental mutations disappear.
4. **Vitest Unit Tests for Critical Logic:**
   - Add fast Node unit tests (`npm test`) for the **SigmaScript compiler**, **combat/range rules** (`slayGoblin`, `hitBoss`, bad keys, immunity potions), **level verification signature**, **difficulty/rating rules**, and **cloud save fingerprinting**.
5. **Strangler-Fig Strategy (Zero "Big Bang" Breakage):**
   - Never delete and rewrite everything in one mega-PR. Execute in **8 small, self-contained milestones**. Every milestone builds cleanly (`npm run build`), passes unit tests (`npm test`), and deploys cleanly to Vercel.

---

## 3. Target Directory Structure

```text
sigmascript/
├── index.html                    # Clean HTML shell (or Vite-assembled view partials)
├── package.json                  # Vite, Tailwind, Vitest, firebase-admin (from Phase 1)
├── vite.config.js                # Builds to dist/, copies/serves public/ assets
├── tailwind.config.js            # Scans index.html + src/**/*.{js,html}
├── vercel.json                   # Serves Vite dist/ + /api/cloud serverless function
├── public/
│   ├── assets/images/            # Existing 15 extracted images
│   ├── deco-atlas.png
│   ├── favicon.* / apple-touch-icon.png / site.webmanifest
├── api/                          # Firebase Vercel API (from FIREBASE_MIGRATION_PLAN.md)
├── src/
│   ├── main.js                   # App bootstrap, view router, global event wiring
│   ├── styles/
│   │   └── main.css              # @tailwind directives + custom .indie-btn / .imsg-* CSS
│   ├── state/
│   │   ├── store.js              # Central reactive/shared state objects
│   │   └── storage.js            # localStorage/sessionStorage helpers (exact legacy keys!)
│   ├── api/
│   │   └── cloud.js              # All /api/cloud calls (levels, saves, chat, collabs, admin)
│   ├── data/
│   │   ├── assets.js             # loadStaticImg() + BOSS_* / SHOP_* image refs
│   │   ├── levels.js             # 68+ core dungeon levels & floor definitions
│   │   ├── backgrounds.js        # 50 procedural backgrounds & renderer helpers
│   │   ├── decorations.js        # Deco atlas manifest & difficulty badges
│   │   ├── blockDesigns.js       # 42 block designs (GD + original SigmaScript)
│   │   ├── memes.js              # MEME_TABLE_CELLS (120 meme coordinates)
│   │   ├── emojis.js             # Categorized Apple emoji catalog
│   │   └── achievements.js       # Achievement catalog & unlock rules
│   ├── engine/
│   │   ├── compiler.js           # SigmaScript lexer/parser/compiler + line error reporting
│   │   ├── gameEngine.js         # Movement, collision, combat, bosses, spells, victory
│   │   └── renderer.js           # POV dungeon canvas renderer, mini-map, particles
│   ├── editor/
│   │   ├── editorCanvas.js       # Infinite grid canvas, zoom, pan, placement, deco/text
│   │   ├── editorVerify.js       # Verification signature & strict re-verify on edit
│   │   ├── playerLevels.js       # Online levels browser, search, star ratings, play/edit
│   │   ├── collabs.js            # Live collab sync, 3s tile placement labels, My Collabs
│   │   └── statsModal.js         # 5-tab Stats Leaderboard (Aura, Beaten, Ach, Coder, Rated)
│   ├── shop/
│   │   ├── shopUi.js             # Shop catalog, purchases, bg/color draggers, equip sync
│   │   ├── iconStudio.js         # Draw Your Own Character canvas modal
│   │   └── memePicker.js         # Periodic Table of Memes interactive modal
│   ├── social/
│   │   ├── account.js            # Sign in, sign up, cloud save/restore, settings, welcome gate
│   │   ├── chat.js               # DMs, group chats, infinite scrollback, friends
│   │   ├── chatMedia.js          # Image copy/paste/drag-drop, compression, voice recorder
│   │   └── notifications.js      # Chat, friend online/level, collab, & Admin Chat Monitor popups
│   └── admin/
│       ├── adminAuth.js          # Owner / Ultimate / Basic role checks & impersonation session
│       ├── adminPanel.js         # Accounts, Levels, Level Requests, Was Banned, Deleted Restore
│       └── adminGroups.js        # Admin Group Chats tab (inspect, chat, ban, lock image, delete)
└── tests/
    ├── compiler.test.js          # Loops, inline comments, syntax errors, line numbers
    ├── combat.test.js            # slayGoblin 1-tile range, hitBoss knockback, bad keys, potions
    ├── verification.test.js      # Strict re-verify signature & rated-only achievement rules
    └── cloudSave.test.js         # Fingerprint skip logic & snapshot merge safety
```

---

## 4. Incremental Execution Milestones (8 Safe Commits)

Each milestone is independently testable and deployable. Never start the next milestone until the current one builds and passes all checks.

### Milestone 0 — Vite, Tailwind & Vitest Harness (Zero Logic Moved)
- Install `vite`, `tailwindcss`, `postcss`, `autoprefixer`, `vitest`.
- Move static public files (`assets/`, `deco-atlas.png`, `favicon*`, `apple-touch-icon.png`, `site.webmanifest`) into `public/` (or configure Vite `publicDir` so URLs stay identical at `/assets/images/...` and `/deco-atlas.png`).
- Verify `npm run build` outputs `dist/index.html` and Vercel serves `dist/` alongside `/api/cloud`.
- **Risk:** Very low. No JS behavior changes yet.

### Milestone 1 — Extract Styles & Remove Tailwind CDN
- Move inline `<style>` (`L50–L467`) into `src/styles/main.css` with `@tailwind base; @tailwind components; @tailwind utilities;`.
- Remove `<script src="https://cdn.tailwindcss.com/3.4.17"></script>` from `index.html`.
- Configure `tailwind.config.js` `content` paths (and safelist any dynamically interpolated color/width classes used in JS template literals!).
- **Verify:** Visually compare Home, Coder, Editor, Shop, Chat, Stats, and Admin Panel to confirm zero missing Tailwind classes.

### Milestone 2 — Extract Pure Data Modules (`src/data/`)
- Move zero-side-effect static data out of `index.html`:
  - `src/data/assets.js` (`loadStaticImg` + `BOSS_*` / `SHOP_*`)
  - `src/data/memes.js` (`MEME_TABLE_CELLS`)
  - `src/data/emojis.js` (Apple emoji categories)
  - `src/data/backgrounds.js` (50 procedural backgrounds)
  - `src/data/decorations.js` (Deco atlas definitions)
  - `src/data/blockDesigns.js` (42 block designs)
  - `src/data/levels.js` (Core handcrafted + 68 dungeon floors)
  - `src/data/achievements.js` (Achievement definitions)
- Expose via `src/main.js` (temporarily bridging to `window` during transition until consumers are modularized).
- **Result:** Cuts ~4,500+ lines out of `index.html` with near-zero risk.

### Milestone 3 — Central State Store & Cloud API Client (`src/state/`, `src/api/cloud.js`)
- Consolidate all `CLOUD_API_URL` `fetch` wrappers (`loadProgress`, `saveProgressToCloudDetailed`, `postLevelToCloudDetailed`, `chatApiCall`, `adminApiCall`, `fetchCloudLevels`, `getLeaderboardStats`, etc.) into `src/api/cloud.js`.
- Consolidate `localStorage`/`sessionStorage` read/write helpers into `src/state/storage.js` preserving **every exact legacy storage key** (see Section 5).
- Move shared mutable state objects into `src/state/store.js`.

### Milestone 4 — Extract Compiler, Game Engine & Renderer (`src/engine/`) + Unit Tests
- Extract:
  - `src/engine/compiler.js` (pure function: SigmaScript text → compiled steps + line map + structured syntax errors)
  - `src/engine/gameEngine.js` (dungeon state machine, movement, guards, goblins, bosses, spells, potions, bad keys, victory/death)
  - `src/engine/renderer.js` (POV camera canvas renderer, mini-map, block designs, backgrounds, deco)
- Write **Vitest unit tests** (`tests/compiler.test.js`, `tests/combat.test.js`) locking in all past bug fixes:
  - `slayGoblin()` strictly 1 block in front / side-adjacent (never 2 blocks away or behind)
  - `hitBoss()` knockback without diagonal drift; Level 10 boss 3 hits / 3 layers of 67s
  - Bad keys only kill on pickup, not on stepping over
  - All immunity potions work cleanly
  - Inline comments, semicolons, single-line loops, and accurate failing line numbers

### Milestone 5 — Extract Shop, Icon Studio, Meme Picker & Achievements (`src/shop/`)
- Extract `shopUi.js`, `iconStudio.js`, `memePicker.js`, and achievements unlock/toast logic.
- Ensure every shop purchase & equipped skin/background immediately triggers cloud save so purchases and equipped runner skins never revert.

### Milestone 6 — Extract Infinite Editor, Player Levels, Live Collabs & Stats (`src/editor/`)
- Extract:
  - `editorCanvas.js` (grid, zoom, pan, 42 block designs, 50 backgrounds, deco color picker, fonts, multi-boss, live Guard direction & Text hints)
  - `editorVerify.js` (`computeLevelVerifySig`, strict re-verification on edit, admin post bypass + auto-rating)
  - `playerLevels.js` (search by name, author metadata, ratings, play/rename/delete)
  - `collabs.js` (live collab polling, 3s tile placement labels, owner/admin controls)
  - `statsModal.js` (5-tab leaderboard: Most Aura, Most Levels Beaten, Most Achievements, Most Coder Levels, Most Rated)
- Add unit tests in `tests/verification.test.js` covering re-verify on edit and rated-only difficulty achievements.

### Milestone 7 — Extract Account, Chat, Chat Media & Notifications (`src/social/`)
- Extract:
  - `account.js` (welcome gate for new visitors, sign-up/sign-in, switch account, unlimited password length, show-password toggle, notification settings)
  - `chat.js` (DMs, group chats, friends star toggle, infinite scrollback preserving scroll position)
  - `chatMedia.js` (Copy button on chat images + lightbox, `Cmd+V`/`Ctrl+V` paste, drag-and-drop, compression, unlimited chunked voice recorder)
  - `notifications.js` (10s auto-close notifications, friend online/level-made/level-beaten, collab notifications, Ultimate Admin live Chat Monitor)
- **Clean seam for Firebase Phase 2:** After this milestone, replacing polling with real-time Firebase listeners only touches `chat.js`, `notifications.js`, and `collabs.js`!

### Milestone 8 — Extract Admin Panel (`src/admin/`) & Final Polish
- Extract `adminAuth.js`, `adminPanel.js`, and `adminGroups.js`.
- Remove temporary `window.*` compatibility bridges added during intermediate milestones.
- Audit unused CSS/JS, verify production bundle sizes, and confirm zero console errors across all views.
- *(Optional)* Split the 2,200-line HTML body in `index.html` into readable partials under `src/views/` assembled at build time via a tiny Vite HTML plugin.

---

## 5. Hard Invariants (Never Break During Refactor)

Preserve **100% backward compatibility** for returning players:

- **Exact `localStorage` / `sessionStorage` keys** (do not rename!):
  - `sigmascript_account_v1`
  - `sigmascript_progress_v1`
  - `sigmascript_shop_v1`
  - `sigmascript_achievements_v1`
  - `sigmascript_community_levels_v1`
  - `sigmascript_dismissed_notifs_v1`
  - `sigmascript_recent_emojis_v1`
  - `sigmascript_view`, `sigmascript_level`, `sigmascript_code`
  - Admin impersonation session storage key (`getAdminSession()`)
- **Exact public asset paths:** `deco-atlas.png`, `assets/images/*.png|jpg`, `favicon.*`, `site.webmanifest`.
- **Exact gameplay & security rules:**
  - New visitors without an account must see the Account modal with Devan's welcome message and cannot play until signed in.
  - Three admin tiers (`owner`, `ultimate`, `basic`) enforced cleanly; impersonating a basic admin shows a basic admin panel.
  - Unrated levels give **0 Aura** and **no difficulty achievements**; `Art` difficulty gives **0 Aura**.
  - Any admin type posting a level automatically rates it to their suggested difficulty.
  - Non-admins must verify levels before posting, and any edit invalidates verification.
  - Banned & deleted accounts are purged from live traces and excluded from the Stats leaderboard.

---

## 6. Verification Checklist (Run After Every Milestone)

### Automated
```bash
npm test          # Vitest suite (compiler, combat, verification, save fingerprinting)
npm run build     # Clean Vite production build (catches broken imports / syntax errors)
```

### Manual Smoke Test (`npm run dev` or Vercel Preview)
1. **Home & Account Gate**: Incognito visit opens Account modal with welcome text; signing in loads exact Aura, level, skins, friends, and achievements.
2. **Coder & Compiler**: Run a level with loops/inline comments → live teal line highlight moves step-by-step; test intentional syntax error → red failed line highlight + clear error banner; verify Goblin kill range & Boss fight.
3. **Shop & Skins**: Equip a meme skin, custom drawing, and custom background → reload page → skin & background persist.
4. **Editor & Player Levels**: Place blocks (42 designs), background (50 presets), deco + color, guard (check direction hint), text (check text hint) → test & post (verify admin auto-rating or non-admin verification gate).
5. **Chat & Media**: Send text, emoji, pasted image (`⌘V`), click **Copy** on a chat image and re-paste, record & play voice message, scroll up to oldest message.
6. **Stats Modal**: Check all 5 tabs (`Most Aura`, `Levels Beaten`, `Achievements`, `Coder Levels`, `Most Rated`).
7. **Admin Panel**: Verify Accounts, Levels, Group Chats, Collabs, Was Banned, and Basic vs. Ultimate permissions.

---

## 7. Quick Prompt to Resume in a Fresh Session

When you're ready to start refactoring in a fresh chat with full tokens, just say:
> *"Read `REFACTOR_PLAN.md` and execute Milestone 0 and Milestone 1, verifying the Vite + Tailwind build before committing."*
