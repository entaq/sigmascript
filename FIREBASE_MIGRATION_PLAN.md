# SigmaScript Migration Plan: Google Sheets + Apps Script → Firebase + Vercel API

## Goal Description

Migrate SigmaScript's backend from **Google Sheets + Google Apps Script** (`appsscript/Code.gs`, ~5,400 lines, 18 sheets, 53 actions) to **Firebase (Firestore + Realtime Database)** served through **Vercel Serverless Functions (`/api/cloud`)** on your existing `www.sigmascript.xyz` deployment — with **zero data loss, zero player disruption, and 100% free-tier operation**.

Because `index.html` routes every cloud call through a single `CLOUD_API_URL` constant, we can execute this safely in **two clean phases**:
- **Phase 1 (Drop-In Backend Swap & Full Data Migration)**: Re-implement the exact 53-action API contract at `/api/cloud` backed by Firebase, migrate all 18 spreadsheet tabs with automated count/integrity checks, verify on a Vercel Preview URL, and flip `CLOUD_API_URL` seamlessly. Every existing username, password, level, chat message, group chat, collab, notification, ban, and Aura balance carries over untouched.
- **Phase 2 (Optional — True Real-Time & Media Upgrade)**: Replace polling intervals (`heartbeat`, chat 3s poll, collab 6s poll) with live Firebase listeners (`onSnapshot` / RTDB `.onDisconnect()`) and move chat images/voice messages to Firebase Storage so messages and collab edits arrive in `<150ms` without 49 KB cell-size limits.

```mermaid
flowchart LR
  subgraph Current["Current Architecture (Apps Script)"]
    FE1["index.html on Vercel"] -->|"1-3s latency + polling"| GAS["Google Apps Script (Code.gs)"]
    GAS -->|"50k char cell limit + LockService"| GS["Google Sheets (18 tabs)"]
  end

  subgraph Target["Target Architecture (Phase 1 & 2)"]
    FE2["index.html on Vercel"] -->|"50-150ms same-origin /api/cloud"| VAPI["Vercel Serverless API (api/cloud.js)"]
    VAPI -->|"firebase-admin SDK"| FS["Cloud Firestore (18 collections + summary docs)"]
    VAPI -->|"0 Firestore reads for heartbeats/polls"| RTDB["Firebase Realtime DB (Presence, Collab live state, Config)"]
    FE2 -.->|"Phase 2: WebSocket live sync"| RTDB
  end
```

---

## User Review Required

> [!IMPORTANT]
> **Why Vercel API Routes + Firebase Spark Plan (No Credit Card Required):**
> Firebase Cloud Functions require upgrading to the paid Blaze plan. By running the server logic in **Vercel Serverless Functions** (`/api/cloud`, included free on your existing Vercel Hobby project) using `firebase-admin`, both **Vercel** and **Firebase (Spark plan)** stay **100% free**.

> [!WARNING]
> **Firestore Free Tier Quota Design (50,000 reads/day, 20,000 writes/day):**
> Naively mapping every Apps Script poll to Firestore document scans would burn through 50k reads/day with just ~10 active players. This plan prevents that by:
> 1. Storing high-frequency ephemeral state (**Presence heartbeats**, **Collab active editors**, **Global Chat toggle**, and **per-user unread/notif version counters**) in **Firebase Realtime Database** (Spark free tier has **no per-read/write count limits** — only 10 GB/mo bandwidth).
> 2. Maintaining 3 single-document caches in Firestore (`meta/leaderboardSummary`, `meta/publicPlayers`, `meta/levelsIndex`) so `getLeaderboardStats`, `searchPlayers`, and `list` cost **1 read** instead of scanning hundreds of docs.

> [!CAUTION]
> **Password Security vs. Ultimate Admin "View Passwords" Feature:**
> Right now Ultimate Admins can view players' passwords in the Admin Panel. During migration, decide how passwords should be stored in Firebase (see **Open Questions** below).

---

## Open Questions

Confirm your preferences on these **4 design decisions** before starting implementation:

1. **Database choice**: Go with **Firebase (Firestore + Realtime DB)** as planned here, or **Supabase (Postgres + Realtime)** (which gives an SQL table viewer that feels closer to Google Sheets)?
2. **Passwords in Firebase**:
   - **Option A (Recommended if you still want Ultimate Admins to view passwords)**: Store a salted `scrypt` hash for login verification **plus** an AES-256-GCM encrypted copy (decrypted only server-side for verified Ultimate Admins using a secret key in Vercel Env Vars). Passwords are never plaintext in the database.
   - **Option B (Maximum security)**: Store only one-way `scrypt` hashes. Nobody can see existing passwords, and Ultimate Admins use the existing **Set Password** button whenever a player forgets theirs.
3. **Migration scope**: Execute **Phase 1 first** (seamless drop-in migration + zero downtime, verify everything is rock-solid on production) and then do **Phase 2** (instant WebSocket chat, live collabs, `.onDisconnect()` presence, and Firebase Storage for full-res photos/voice) as a clean follow-up? *(Recommended)*
4. **Firebase setup**: Create a free Firebase project in [console.firebase.google.com](https://console.firebase.google.com/) (enable **Cloud Firestore** + **Realtime Database**, generate a Service Account JSON key, and paste the env vars into Vercel).

---

## Proposed Changes

### 1. Project & Vercel Configuration

Currently the repo is a static HTML deployment with no `package.json` or `vercel.json`. Adding these enables Node.js Serverless Functions at `/api/cloud` while continuing to serve `index.html` and static assets unchanged.

#### `[NEW]` `package.json`
- Declare `"type": "module"`, Node `>=20`, and dependencies:
  - `firebase-admin` (Firestore + Realtime Database server SDK)
- Add scripts:
  - `"migrate:export"` — exports authenticated snapshot from Apps Script to `backups/` (gitignored)
  - `"migrate:import"` — idempotently imports snapshot into Firebase + runs parity check
  - `"test:api"` — runs automated endpoint parity suite against local/preview `/api/cloud`

#### `[NEW]` `vercel.json`
- Configure `/api/cloud.js` with `maxDuration: 30` and clean headers.
- Keep static caching for `deco-atlas.png` and favicons while `index.html` stays fresh.

#### `[NEW]` `.gitignore`
- Explicitly ignore `node_modules/`, `.env`, `.env.local`, `backups/`, and any `*-firebase-adminsdk-*.json` service account files so credentials and player snapshots can **never** be committed to GitHub.

---

### 2. Firebase Data Model (Complete 18-Tab Mapping)

Every one of the **18 spreadsheet tabs** and **2 `PropertiesService` keys** in `appsscript/Code.gs` maps 1-to-1 with zero lost fields:

| Current Google Sheet Tab | Target Store & Path | Document ID | Key Fields / Indexes |
| :--- | :--- | :--- | :--- |
| `Users` | Firestore `users/{nameKey}` | `nameKey` | `displayName`, `ownerToken`, `claimedAt` |
| `Saves` | Firestore `saves/{nameKey}` | `nameKey` | `username`, `pinHash`, `pinEnc` (per Q2), `ownerToken`, `updatedAt`, `saveData` (native map, no stringified JSON limit!), `adminSync` (replaces `PropertiesService` `ADMSYNC_*`) |
| `Levels` | Firestore `levels/{uid}` | `uid` | `title`, `author`, `authorKey`, `difficulty`, `requestedDifficulty`, `adminRated`, `adminRatedBy`, `adminRatedAt`, `postedAt`, `ratingSum`, `ratingCount`, `ratingsByUser`, `levelData` |
| `Admins` | Firestore `admins/{nameKey}` | `nameKey` | `role` (`owner`/`ultimate`/`basic`), `grantedBy`, `grantedAt` |
| `Banned` | Firestore `banned/{nameKey}` | `nameKey` | `ownerToken`, `bannedAt`, `reason`, `displayName` |
| `AccountLocks` | Firestore `accountLocks/{nameKey}` | `nameKey` | `lockName`, `lockPin`, `chatBlocked`, `lockedBy`, `lockedAt` |
| `DeletedAccounts` | Firestore `deletedAccounts/{id}` | `${nameKey}_${deletedAt}` | `nameKey`, `originalUsername`, `deletedBy`, `deletedAt`, `pinHash`/`pinEnc`, `ownerToken`, `saveData`, `wasAdmin` |
| `DeletedLevels` | Firestore `deletedLevels/{uid}` | `uid` | Full level doc + `deletedBy`, `deletedAt` |
| `AccountHistory` | Firestore `accountHistory/{id}` | Auto ID | `nameKey`, `event`, `byAdmin`, `at`, `detail` (indexed by `nameKey` + `at`) |
| `Messages` | Firestore `messages/{msgId}` | `msgId` | `convoKey`, `fromKey`, `fromUser`, `toKey`, `toUser`, `text`, `createdAt`, `readAt`, `notifDismissedAt`, `media` (indexed by `convoKey` + `createdAt`, and `toKey` + `readAt`) |
| `Groups` | Firestore `groups/{groupId}` | `groupId` | `name`, `creatorKey`, `members[]`, `banned[]`, `imageDataUrl`, `imageLocked`, `createdAt`, `updatedAt` |
| `VoiceChunks` | Firestore `voiceChunks/{voiceId}` | `voiceId` | Combined audio doc (up to 1 MB native in Phase 1; Firebase Storage URL in Phase 2) + `chunks` subcollection fallback for huge recordings |
| `Collabs` | Firestore `collabs/{collabId}` | `collabId` | `title`, `ownerKey`, `ownerUser`, `members[]`, `draft`, `version`, `lastEditSummary`, `createdAt`, `updatedAt` |
| `CollabEdits` | Firestore `collabs/{collabId}/edits/{eventId}` | `eventId` | `actorKey`, `actorUser`, `actionText`, `x`, `y`, `tileType`, `createdAt` |
| `AdminLevelRequests` | Firestore `adminLevelRequests/{reqId}` | `reqId` | `fromKey`, `fromUser`, `title`, `verifySig`, `status`, `createdAt`, `decidedBy`, `decidedAt`, `levelData` |
| `ActivityEvents` | Firestore `activityEvents/{eventId}` | `eventId` | `type`, `actorKey`, `actorUser`, `levelUid`, `levelTitle`, `suggestedDiff`, `levelId`, `createdAt`, `dismissedBy` |
| `OtherNotifications` | Firestore `otherNotifications/{notifId}` | `notifId` | `targetKey`, `category`, `title`, `body`, `actorKey`, `actorUser`, `meta`, `createdAt`, `dismissed` (indexed by `targetKey` + `dismissed`) |
| `Presence` | **RTDB** `/presence/{nameKey}` | `nameKey` | `username`, `ownerToken`, `lastSeenAt` (0 Firestore writes!) |
| `Collabs.activeEditorsJson` | **RTDB** `/collabActive/{collabId}/{nameKey}` | `nameKey` | `username`, `lastSeenAt` (0 Firestore writes!) |
| `PropertiesService` (`GLOBAL_CHAT_ENABLED`) | **RTDB** `/config/globalChatEnabled` | — | Boolean `true`/`false` |
| *(New — Quota Optimization)* | Firestore `meta/leaderboardSummary`, `meta/publicPlayers` | Singleton docs | Pre-computed player directory & leaderboard stats so `getLeaderboardStats` and `searchPlayers` cost **1 Firestore read** |

#### `[NEW]` `firestore.indexes.json`
- Composite indexes for:
  - `messages`: `(convoKey ASC, createdAt ASC)` and `(toKey ASC, readAt ASC, createdAt DESC)`
  - `otherNotifications`: `(targetKey ASC, dismissed ASC, createdAt DESC)`
  - `accountHistory`: `(nameKey ASC, at DESC)`
  - `activityEvents`: `(createdAt DESC)`

#### `[NEW]` `firestore.rules` & `database.rules.json`
- In **Phase 1**, lock both Firestore and RTDB down to `allow read, write: if false;` for direct client access — **all** reads/writes go through our authenticated server-side `firebase-admin` SDK in `/api/cloud`, so no client can tamper with Aura, ratings, admin roles, or other users' DMs.

---

### 3. Modular Vercel Backend (`/api/cloud`)

Instead of a single 5,400-line monolith, split the Vercel backend into clean, testable modules under `api/`:

#### `[NEW]` `api/cloud.js`
- Single HTTP entry point handling both `GET ?action=...` and `POST` (accepting both `application/json` and `text/plain;charset=utf-8` so existing `index.html` requests work with zero payload changes).
- Dispatches all **53 actions** to domain handlers and returns identical JSON response shapes (`{ ok: true, ... }` / `{ ok: false, error: '...' }`).
- Returns `version: '3.0-firebase'` on `action=ping`.

#### `[NEW]` `api/_lib/firebase.js`
- Singleton `firebase-admin` initializer reading credentials from Vercel Environment Variables (`FIREBASE_PROJECT_ID`, `FIREBASE_CLIENT_EMAIL`, `FIREBASE_PRIVATE_KEY`, `FIREBASE_DATABASE_URL`).
- Exports `db` (Firestore) and `rtdb` (Realtime Database).

#### `[NEW]` `api/_lib/auth.js`
- `normalizeName_`, `verifyAdmin_` (owner / ultimate / basic roles + `requireUltimate`), `verifyPlayer_`, `isBanned_`, password verification & encryption/hashing helper (per Q2).

#### `[NEW]` `api/_lib/handlers/accounts.js`
- Handles: `claimUsername`, `loadProgress`, `saveProgress`, `checkAdmin`, `heartbeat`, `getLeaderboardStats`, `recordLevelBeaten`, `searchPlayers`.
- Updates `meta/leaderboardSummary` and `meta/publicPlayers` incrementally on save/beat/claim so reads stay tiny.

#### `[NEW]` `api/_lib/handlers/levels.js`
- Handles: `list`, `post` (including v2.36 auto-rating for all admin types!), `rate`, `renameLevel`, `delete`, `submitLevelToAdmins`.

#### `[NEW]` `api/_lib/handlers/chat.js`
- Handles: `listConversations`, `getChatMessages` (full history, no 200-cap), `sendMessage` (including Ultimate Admin live `admin_chat_monitor` notifications), `dismissNotification`, `dismissOtherNotification`, `createGroupChat`, `updateGroupChat`, `uploadVoiceChunk`, `getVoiceAudio`.

#### `[NEW]` `api/_lib/handlers/collabs.js`
- Handles: `createOrInviteCollab`, `listMyCollabs`, `getCollab`, `pollCollab` (active editors stored in RTDB), `pushCollabEdit`, `deleteCollab`.

#### `[NEW]` `api/_lib/handlers/admin.js`
- Handles all **24 admin actions**: `adminList`, `adminListGroups`, `adminUpdateGroupImage`, `adminGroupBan`, `adminLoginAs`, `adminSetPin`, `adminSetIcon`, `adminAddAura`, `adminSetLevel`, `adminSetGlobalChat`, `adminDecideLevelRequest`, `adminDeleteGroupChat`, `adminBan` (with full trace purge!), `adminUnbanAll`, `adminSetAdmin`, `adminDeleteAccount` (with full trace purge!), `adminRestoreAccount`, `adminRestoreLevel`, `adminRateDifficulty`, `adminRenameLevel`, `adminRenameUser`, `adminSetLocks`, `adminListCollabs`, `adminClaimCollab`.

---

### 4. One-Shot Idempotent Migration & Export Tooling

#### `[MODIFY]` `appsscript/Code.gs`
- Add a single **Ultimate-Admin-only** read-only export action `adminExportSnapshot` that reads all 18 sheets + `PropertiesService` (`GLOBAL_CHAT_ENABLED` + `ADMSYNC_*`) in one authenticated JSON response. (Requires verified Owner/Ultimate Admin credentials; makes zero writes.)

#### `[NEW]` `scripts/migrate-from-sheets.mjs`
- Authenticated CLI script that:
  1. Calls `adminExportSnapshot` on Apps Script and writes a local timestamped backup to `backups/sheets-snapshot-<ts>.json`.
  2. Transforms every row across all 18 sheets into clean typed Firestore documents + RTDB entries (encrypting/hashing PINs per Q2, deduplicating duplicate `Saves` rows by keeping the newest `updatedAt`, preserving `ratingsByUser`, `adminRated`, `mediaJson`, `voiceChunks`, `banned`, `deletedAccounts`, `deletedLevels`, etc.).
  3. Commits in idempotent 400-doc Firestore batches (`set(..., { merge: false })` keyed by deterministic IDs so re-running for the final cutover delta never duplicates data).
  4. Rebuilds `meta/leaderboardSummary` and `meta/publicPlayers` from the migrated data.
  5. Runs an automatic **Parity Audit Report** comparing:
     - Exact row/doc counts for all 18 collections
     - Sum of all players' Aura & total rated levels
     - Spot-check of every admin role, every banned user, and every published level UID

---

### 5. Frontend Switchover

#### `[MODIFY]` `index.html`
- Phase 1 change is **1 clean line** (plus a `?backend=sheets` emergency fallback flag if needed during testing):
  ```js
  const LEGACY_SHEETS_API_URL = 'https://script.google.com/macros/s/AKfycbyynsRSrP8PfftP7ITCkiYytuBaQrj5uNMYtoUYApN8Z99KgcAoYfxR4rEWnLHn0QZL/exec';
  const CLOUD_API_URL = (typeof location !== 'undefined' && (location.protocol === 'http:' || location.protocol === 'https:'))
    ? '/api/cloud'
    : 'https://www.sigmascript.xyz/api/cloud';
  ```
- No changes to localStorage keys, player session format, gameplay, or UI!

---

### 6. Zero-Downtime Cutover & Rollback Sequence

```mermaid
sequenceDiagram
  participant User as Devan (Owner)
  participant Preview as Vercel Preview (/api/cloud)
  participant Prod as www.sigmascript.xyz
  participant Sheets as Google Sheets (Apps Script)
  participant FB as Firebase (Firestore + RTDB)

  Note over Prod,Sheets: Production stays 100% live on Google Sheets during all testing
  User->>FB: Create free Spark project + add env vars to Vercel
  Sheets->>FB: Dry-run migration (scripts/migrate-from-sheets.mjs)
  User->>Preview: Test login, levels, shop, chat, collabs, admin on Preview URL
  Note over Sheets,FB: Cutover (~30 seconds)
  Sheets->>FB: Final idempotent delta sync
  User->>Prod: Merge branch to main (Vercel deploys /api/cloud + updated index.html)
  Note over Sheets: Keep Google Sheet untouched for 30 days as cold backup (1-line rollback)
```

---

## Verification Plan

### Automated Tests
1. **Migration Parity Check** (run inside `npm run migrate:import`):
   - Verifies 100% count match across all 18 sheets → Firestore/RTDB collections.
   - Verifies total Aura sum across active players, total published & rated levels, and exact admin/banned sets match the Google Sheet snapshot.
2. **API Contract Test Suite (`scripts/test-api-parity.mjs`)**:
   - Run via `npm run test:api` against the local/preview `/api/cloud` using a dedicated disposable test account (`__migration_smoke_test__`, cleaned up afterward — never touching real players!):
     - `ping` returns `version: "3.0-firebase"` and all expected actions.
     - `list` & `getLeaderboardStats` return identical player stats and rated level counts as live Apps Script.
     - Full lifecycle smoke test on disposable test account: `claimUsername` → `saveProgress` → `loadProgress` → `heartbeat` → `post` → `rate` → `renameLevel` → `sendMessage` → `getChatMessages` → `createOrInviteCollab` → `pollCollab` → `delete` → cleanup.
     - Security checks: non-admin rejected on all admin endpoints; basic admin rejected on ultimate-only actions (`adminBan`, `adminDeleteAccount`, `adminSetAdmin`, `adminSetGlobalChat`).
3. **Syntax & Build Check**:
   - `node -c` across all `api/**/*.js` and extracted inline script from `index.html`.

### Manual Verification (on Vercel Preview URL before merging to `main`)
1. Sign in as `TheRealDevan` — verify Aura, unlocked floors, shop skins, custom character drawing, friends, and achievements match production identically.
2. Open **Player Levels** and **Stats → Most Rated** — verify levels, ratings, and leaderboard order match production (and load dramatically faster).
3. Send a text message, pasted image, and voice message in **Chat** — verify instant delivery and notification popup.
4. Open **The Editor**, post a test level (verify admin auto-rating works), open a **Collab**, and verify live edits sync.
5. Open the **Admin Panel** — verify Accounts, Levels, Group Chats, Collabs, Was Banned, and Basic vs. Ultimate Admin permissions all work cleanly.
6. Approve final delta sync + merge to `main`!

---

## Phase 2 Roadmap (Follow-up After Phase 1 Is Verified Stable)
Once Phase 1 is happily running in production:
1. **Instant Real-Time Chat & Notifications**: Add read-only Firestore/RTDB live listeners for active chat threads and notifications (cuts latency from 3s polling to `<100ms`).
2. **True Instant Presence**: Use Firebase RTDB `.onDisconnect()` so friends see players go online/offline immediately when tabs open or close.
3. **Real-Time Live Collabs**: Stream tile edits directly via RTDB so collaborators see each other's placements live with zero 6-second delay.
4. **Firebase Storage for Full-Res Media**: Store chat photos, group icons, and unlimited voice recordings in Firebase Storage instead of base64 chunks.
