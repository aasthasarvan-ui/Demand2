import electronBuildCmdRaw from '../../electron/BUILD_PORTABLE_EXE.cmd?raw';
import electronMainCjsRaw from '../../electron/main.cjs?raw';
import electronPackageJsonRaw from '../../electron/package.json?raw';
import electronPreloadCjsRaw from '../../electron/preload.cjs?raw';
import electronReadmeRaw from '../../electron/README_EXE_BUILD.txt?raw';
import { idbGetJson } from './localDbStorage';
import { createZipArchiveBlob, ZipEntryInput } from './simpleZip';

export interface OfflineHtmlSeedPayload {
  seedId: string;
  createdAt: string;
  includeData: boolean;
  storage: Record<string, string>;
  idb?: Record<string, unknown>;
}

export interface OfflineHtmlExportResult {
  filename: string;
  includedData: boolean;
  storageKeyCount: number;
  recordSummary: {
    pending: number;
    archive: number;
    backups: number;
  };
  sizeBytes: number;
}

const OFFLINE_SEED_APPLIED_KEY = 'gaadidispatch_offline_applied_seed_id';

function isAppStorageKey(key: string): boolean {
  if (!key || key === OFFLINE_SEED_APPLIED_KEY) return false;
  return (
    key.startsWith('gaadidispatch_') ||
    key.startsWith('gaadi_') ||
    key.startsWith('gd_')
  );
}

declare global {
  interface Window {
    __GD_STANDALONE_OFFLINE__?: boolean;
  }
}

export function isRunningStandaloneOfflineHtml(): boolean {
  if (typeof window === 'undefined' || typeof document === 'undefined') return false;
  return (
    window.__GD_STANDALONE_OFFLINE__ === true ||
    window.location.protocol === 'file:' ||
    Boolean(document.querySelector('meta[name="gd-standalone-offline"]'))
  );
}

async function collectWorkspaceStorageSnapshot(): Promise<{
  storage: Record<string, string>;
  idb: Record<string, unknown>;
  recordSummary: { pending: number; archive: number; backups: number };
}> {
  const storage: Record<string, string> = {};
  const idb: Record<string, unknown> = {};
  const recordSummary = { pending: 0, archive: 0, backups: 0 };

  if (typeof window === 'undefined') {
    return { storage, idb, recordSummary };
  }

  for (let i = 0; i < window.localStorage.length; i += 1) {
    const key = window.localStorage.key(i);
    if (!key || !isAppStorageKey(key)) continue;

    const val = window.localStorage.getItem(key);
    if (typeof val !== 'string') continue;
    storage[key] = val;

    try {
      if (key === 'gaadidispatch_v16_cleaned') {
        const parsed = JSON.parse(val);
        if (Array.isArray(parsed)) recordSummary.pending = parsed.length;
      } else if (key === 'gaadidispatch_v16_archive') {
        const parsed = JSON.parse(val);
        if (Array.isArray(parsed)) recordSummary.archive = parsed.length;
      } else if (key === 'gaadidispatch_v16_backups') {
        const parsed = JSON.parse(val);
        if (Array.isArray(parsed)) recordSummary.backups = parsed.length;
      }
    } catch {
      // Ignore parse counts safely
    }
  }

  // Also capture IndexedDB large stores (backups, VL06O snapshot, and any overflow cleaned/archive) so full data migrates cleanly
  try {
    const [idbBackups, idbReco, idbCleaned, idbArchive] = await Promise.all([
      idbGetJson<unknown[]>('backups_v1'),
      idbGetJson<unknown>('last_sap_reco_v1'),
      idbGetJson<unknown[]>('cleaned_v1'),
      idbGetJson<unknown[]>('archive_v1'),
    ]);
    if (Array.isArray(idbBackups) && idbBackups.length > 0) {
      idb.backups_v1 = idbBackups;
      recordSummary.backups = Math.max(recordSummary.backups, idbBackups.length);
    }
    if (idbReco && typeof idbReco === 'object') {
      idb.last_sap_reco_v1 = idbReco;
    }
    if (Array.isArray(idbCleaned) && idbCleaned.length > 0) {
      idb.cleaned_v1 = idbCleaned;
      recordSummary.pending = Math.max(recordSummary.pending, idbCleaned.length);
    }
    if (Array.isArray(idbArchive) && idbArchive.length > 0) {
      idb.archive_v1 = idbArchive;
      recordSummary.archive = Math.max(recordSummary.archive, idbArchive.length);
    }
  } catch {
    // Ignore IndexedDB unavailability safely
  }

  return { storage, idb, recordSummary };
}

function escapeJsonForHtmlScript(payload: OfflineHtmlSeedPayload): string {
  return JSON.stringify(payload)
    .replace(/</g, '\\u003c')
    .replace(/>/g, '\\u003e')
    .replace(/&/g, '\\u0026');
}

function buildPristineHtmlFromCurrentStandaloneDom(): string {
  if (typeof document === 'undefined') {
    throw new Error('Document unavailable for offline HTML reconstruction.');
  }
  const bundleScriptEl = document.querySelector('script[data-gd-bundle="1"]');
  const bundleJs = bundleScriptEl?.textContent || '';
  if (!bundleJs.trim()) {
    throw new Error('Standalone bundle script DOM mein nahi mila.');
  }

  const headParts: string[] = [];
  const headChildren = Array.from(document.head.children);
  headChildren.forEach((el) => {
    const tag = el.tagName.toLowerCase();
    if (tag === 'meta' || tag === 'title') {
      headParts.push(`    ${el.outerHTML}`);
    } else if (tag === 'link') {
      const rel = (el.getAttribute('rel') || '').toLowerCase();
      if (rel !== 'modulepreload' && rel !== 'manifest') {
        headParts.push(`    ${el.outerHTML}`);
      }
    } else if (tag === 'style') {
      headParts.push(`    ${el.outerHTML}`);
    } else if (tag === 'script' && el.id === 'gd-offline-boot') {
      headParts.push(`    ${el.outerHTML}`);
    }
  });

  const hasOfflineMeta = Boolean(document.querySelector('meta[name="gd-standalone-offline"]'));
  if (!hasOfflineMeta) {
    headParts.push('    <meta name="gd-standalone-offline" content="1" />');
  }
  const hasBootScript = Boolean(document.getElementById('gd-offline-boot'));
  if (!hasBootScript) {
    headParts.push(
      '    <script id="gd-offline-boot">window.__GD_STANDALONE_OFFLINE__ = true;</script>'
    );
  }

  const safeBundleJs = bundleJs
    .replace(/<\/script/gi, '\\x3c/script')
    .replace(/<script/gi, '\\x3cscript')
    .replace(/<!--/g, '\\x3c!--');

  return [
    '<!doctype html>',
    '<html lang="en">',
    '  <head>',
    ...headParts,
    '  </head>',
    '  <body class="bg-slate-50 text-slate-900 antialiased">',
    '    <div id="root"></div>',
    `    <script data-gd-bundle="1">\n${safeBundleJs}\n    </script>`,
    '  </body>',
    '</html>',
  ].join('\n');
}

async function loadBaseStandaloneHtmlTemplate(): Promise<string> {
  if (isRunningStandaloneOfflineHtml() && document.querySelector('script[data-gd-bundle="1"]')) {
    return buildPristineHtmlFromCurrentStandaloneDom();
  }

  const res = await fetch('/gaadidispatch-offline.html', { cache: 'no-store' });
  if (!res.ok) {
    throw new Error(
      `Offline HTML bundle load nahi hua (HTTP ${res.status}). App rebuild karke dobara try karein.`
    );
  }
  const text = await res.text();
  if (
    !text.includes('gd-standalone-offline') ||
    !text.includes('data-gd-bundle="1"') ||
    !text.includes('<div id="root"></div>')
  ) {
    throw new Error(
      'Offline single-file HTML bundle abhi build nahi hua hai. Kripya build run karke dubara try karein.'
    );
  }
  return text;
}

function getDateStamp(): string {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  const hh = String(now.getHours()).padStart(2, '0');
  const mm = String(now.getMinutes()).padStart(2, '0');
  return `${y}${m}${d}_${hh}${mm}`;
}

function toCrlf(text: string): string {
  return text.replace(/\r?\n/g, '\r\n');
}

function triggerBlobDownload(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}

async function buildStandaloneOfflineHtmlDocument(includeCurrentData: boolean): Promise<{
  html: string;
  storageKeyCount: number;
  recordSummary: { pending: number; archive: number; backups: number };
}> {
  let html = await loadBaseStandaloneHtmlTemplate();

  // Strip any previously embedded offline seed before writing fresh seed
  html = html.replace(
    /<script\b[^>]*id=["']gd-offline-seed["'][^>]*>[\s\S]*?<\/script>\s*/gi,
    ''
  );

  const { storage, idb, recordSummary } = includeCurrentData
    ? await collectWorkspaceStorageSnapshot()
    : { storage: {}, idb: {}, recordSummary: { pending: 0, archive: 0, backups: 0 } };

  const storageKeyCount = Object.keys(storage).length;
  const hasIdbEntries = Object.keys(idb).length > 0;

  if (includeCurrentData && (storageKeyCount > 0 || hasIdbEntries)) {
    const seedPayload: OfflineHtmlSeedPayload = {
      seedId: `gd_seed_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`,
      createdAt: new Date().toISOString(),
      includeData: true,
      storage,
      ...(hasIdbEntries ? { idb } : {}),
    };
    const escapedJson = escapeJsonForHtmlScript(seedPayload);
    const seedTag = `    <script id="gd-offline-seed" type="application/json">${escapedJson}</script>\n`;

    if (html.includes('<script data-gd-bundle="1">')) {
      html = html.replace(
        '<script data-gd-bundle="1">',
        () => `${seedTag}    <script data-gd-bundle="1">`
      );
    } else {
      html = html.replace('</body>', () => `${seedTag}  </body>`);
    }
  }

  return { html, storageKeyCount, recordSummary };
}

async function resolveAppIconPngBytes(): Promise<Uint8Array> {
  if (typeof window !== 'undefined' && window.location.protocol !== 'file:') {
    try {
      const res = await fetch('/pwa-512x512.png', { cache: 'no-store' });
      if (res.ok) {
        const buf = await res.arrayBuffer();
        if (buf.byteLength > 100) return new Uint8Array(buf);
      }
    } catch {
      // Fallback cleanly to canvas-generated PNG below
    }
  }

  if (typeof document !== 'undefined') {
    const appleLink = document.querySelector('link[rel="apple-touch-icon"]') as HTMLLinkElement | null;
    if (appleLink?.href?.startsWith('data:image/png;base64,')) {
      try {
        const b64 = appleLink.href.split(',')[1] || '';
        const bin = atob(b64);
        const bytes = new Uint8Array(bin.length);
        for (let i = 0; i < bin.length; i += 1) bytes[i] = bin.charCodeAt(i);
        if (bytes.byteLength > 100) return bytes;
      } catch {
        // Ignore
      }
    }

    try {
      const canvas = document.createElement('canvas');
      canvas.width = 512;
      canvas.height = 512;
      const ctx = canvas.getContext('2d');
      if (ctx) {
        ctx.fillStyle = '#1e3a8a';
        ctx.fillRect(0, 0, 512, 512);
        ctx.fillStyle = '#0ea5e9';
        ctx.fillRect(36, 36, 440, 440);
        ctx.fillStyle = '#1e3a8a';
        ctx.fillRect(52, 52, 408, 408);
        ctx.fillStyle = '#ffffff';
        ctx.font = 'bold 190px sans-serif';
        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';
        ctx.fillText('GD', 256, 266);
        const blob = await new Promise<Blob | null>((resolve) =>
          canvas.toBlob((b) => resolve(b), 'image/png')
        );
        if (blob) {
          return new Uint8Array(await blob.arrayBuffer());
        }
      }
    } catch {
      // Fallback empty handled cleanly
    }
  }

  return new Uint8Array(0);
}

export async function exportExactOfflineHtmlApp(options: {
  includeCurrentData: boolean;
}): Promise<OfflineHtmlExportResult> {
  const { html, storageKeyCount, recordSummary } = await buildStandaloneOfflineHtmlDocument(
    options.includeCurrentData
  );

  const stamp = getDateStamp();
  const filename = options.includeCurrentData
    ? `GaadiDispatch_Offline_With_Data_${stamp}.html`
    : `GaadiDispatch_Offline_App_${stamp}.html`;

  const blob = new Blob([html], { type: 'text/html;charset=utf-8' });
  triggerBlobDownload(blob, filename);

  return {
    filename,
    includedData: options.includeCurrentData,
    storageKeyCount,
    recordSummary,
    sizeBytes: blob.size,
  };
}

export async function exportWindowsPortableLauncherKit(options: {
  includeCurrentData: boolean;
}): Promise<OfflineHtmlExportResult> {
  const { html, storageKeyCount, recordSummary } = await buildStandaloneOfflineHtmlDocument(
    options.includeCurrentData
  );

  const cmdScript = toCrlf(`@echo off
setlocal enableextensions
set "APP_DIR=%~dp0"
if "%APP_DIR:~-1%"=="\\" set "APP_DIR=%APP_DIR:~0,-1%"
set "HTML_FILE=%APP_DIR%\\GaadiDispatch_Offline.html"
set "DATA_DIR=%APP_DIR%\\GaadiDispatch_Data"

if not exist "%HTML_FILE%" (
  echo [ERROR] GaadiDispatch_Offline.html missing in "%APP_DIR%".
  pause
  exit /b 1
)

if not exist "%DATA_DIR%" mkdir "%DATA_DIR%"

set "URL_PATH=%HTML_FILE:\\=/%"
set "APP_URL=file:///%URL_PATH%"

set "BROWSER_EXE="
if exist "%ProgramFiles(x86)%\\Microsoft\\Edge\\Application\\msedge.exe" set "BROWSER_EXE=%ProgramFiles(x86)%\\Microsoft\\Edge\\Application\\msedge.exe"
if not defined BROWSER_EXE if exist "%ProgramFiles%\\Microsoft\\Edge\\Application\\msedge.exe" set "BROWSER_EXE=%ProgramFiles%\\Microsoft\\Edge\\Application\\msedge.exe"
if not defined BROWSER_EXE if exist "%ProgramFiles%\\Google\\Chrome\\Application\\chrome.exe" set "BROWSER_EXE=%ProgramFiles%\\Google\\Chrome\\Application\\chrome.exe"
if not defined BROWSER_EXE if exist "%ProgramFiles(x86)%\\Google\\Chrome\\Application\\chrome.exe" set "BROWSER_EXE=%ProgramFiles(x86)%\\Google\\Chrome\\Application\\chrome.exe"
if not defined BROWSER_EXE if exist "%LocalAppData%\\Google\\Chrome\\Application\\chrome.exe" set "BROWSER_EXE=%LocalAppData%\\Google\\Chrome\\Application\\chrome.exe"

if defined BROWSER_EXE (
  start "" "%BROWSER_EXE%" --app="%APP_URL%" --user-data-dir="%DATA_DIR%" --no-first-run --disable-default-apps
) else (
  start "" "%HTML_FILE%"
)
endlocal
`);

  const shortcutVbs = toCrlf(`Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
baseDir = fso.GetParentFolderName(WScript.ScriptFullName)
cmdPath = fso.BuildPath(baseDir, "Start_GaadiDispatch_Portable.cmd")
desktopPath = shell.SpecialFolders("Desktop")
lnkPath = fso.BuildPath(desktopPath, "GaadiDispatch Portable.lnk")

Set shortcut = shell.CreateShortcut(lnkPath)
shortcut.TargetPath = cmdPath
shortcut.WorkingDirectory = baseDir
shortcut.WindowStyle = 7
shortcut.Description = "GaadiDispatch Portable Offline Dispatch App"

edge32 = shell.ExpandEnvironmentStrings("%ProgramFiles(x86)%\\Microsoft\\Edge\\Application\\msedge.exe")
edge64 = shell.ExpandEnvironmentStrings("%ProgramFiles%\\Microsoft\\Edge\\Application\\msedge.exe")
If fso.FileExists(edge32) Then
  shortcut.IconLocation = edge32 & ",0"
ElseIf fso.FileExists(edge64) Then
  shortcut.IconLocation = edge64 & ",0"
End If
shortcut.Save

MsgBox "Desktop par 'GaadiDispatch Portable' shortcut ban gaya hai!" & vbCrLf & "Ab aap sidhe Desktop icon se bina install aur bina internet app khol sakte hain.", 64, "GaadiDispatch Portable"
`);

  const readmeTxt = toCrlf(`GaadiDispatch — Windows Portable Launcher Kit (Zero-Install)
=============================================================

Features:
- Bina kisi installation aur bina internet ke Windows 10/11 PC par chalta hai.
- Software jaisi dedicated App Window me khulta hai (bina browser tabs/address bar).
- Aapka saara workspace data isi folder ke andar "GaadiDispatch_Data" me save rahta hai
  (normal browser cache/history delete karne par bhi data safe rahta hai!).

Kaise Chalayein:
1. Is ZIP file par right-click karke "Extract All..." karein (jaise D:\\GaadiDispatch_Portable\\ ya Pendrive).
2. Extract kiye folder me "Start_GaadiDispatch_Portable.cmd" par double-click karein.
3. (Optional) Desktop par icon banane ke liye "Create_Desktop_Shortcut.vbs" par double-click karein.

Data Transfer / Backup Tip:
- Poore extracted folder (jisme GaadiDispatch_Data folder hai) ko USB Pendrive ya doosre PC par
  copy karne se aapka saara saved data bhi wahan saath transfer ho jayega.
`);

  const stamp = getDateStamp();
  const rootFolder = 'GaadiDispatch_Windows_Portable';
  const blob = await createZipArchiveBlob([
    { path: `${rootFolder}/Start_GaadiDispatch_Portable.cmd`, data: cmdScript },
    { path: `${rootFolder}/Create_Desktop_Shortcut.vbs`, data: shortcutVbs },
    { path: `${rootFolder}/GaadiDispatch_Offline.html`, data: html },
    { path: `${rootFolder}/README_Windows_Portable.txt`, data: readmeTxt },
  ]);

  const filename = options.includeCurrentData
    ? `GaadiDispatch_Windows_Portable_With_Data_${stamp}.zip`
    : `GaadiDispatch_Windows_Portable_${stamp}.zip`;

  triggerBlobDownload(blob, filename);

  return {
    filename,
    includedData: options.includeCurrentData,
    storageKeyCount,
    recordSummary,
    sizeBytes: blob.size,
  };
}

export async function exportPortableExeBuilderKit(options: {
  includeCurrentData: boolean;
}): Promise<OfflineHtmlExportResult> {
  const [{ html, storageKeyCount, recordSummary }, iconBytes] = await Promise.all([
    buildStandaloneOfflineHtmlDocument(options.includeCurrentData),
    resolveAppIconPngBytes(),
  ]);

  const entries: ZipEntryInput[] = [
    { path: 'GaadiDispatch_EXE_Builder/main.cjs', data: electronMainCjsRaw },
    { path: 'GaadiDispatch_EXE_Builder/preload.cjs', data: electronPreloadCjsRaw },
    { path: 'GaadiDispatch_EXE_Builder/package.json', data: electronPackageJsonRaw },
    { path: 'GaadiDispatch_EXE_Builder/BUILD_PORTABLE_EXE.cmd', data: toCrlf(electronBuildCmdRaw) },
    { path: 'GaadiDispatch_EXE_Builder/README_EXE_BUILD.txt', data: toCrlf(electronReadmeRaw) },
    { path: 'GaadiDispatch_EXE_Builder/app.html', data: html },
  ];

  if (iconBytes.byteLength > 100) {
    entries.push({
      path: 'GaadiDispatch_EXE_Builder/icon.png',
      data: iconBytes,
    });
  }

  const blob = await createZipArchiveBlob(entries);
  const stamp = getDateStamp();
  const filename = options.includeCurrentData
    ? `GaadiDispatch_EXE_Builder_With_Data_${stamp}.zip`
    : `GaadiDispatch_EXE_Builder_Kit_${stamp}.zip`;

  triggerBlobDownload(blob, filename);

  return {
    filename,
    includedData: options.includeCurrentData,
    storageKeyCount,
    recordSummary,
    sizeBytes: blob.size,
  };
}

export async function exportAndroidApkBuilderKit(options: {
  includeCurrentData: boolean;
}): Promise<OfflineHtmlExportResult> {
  const [{ html, storageKeyCount, recordSummary }, iconBytes] = await Promise.all([
    buildStandaloneOfflineHtmlDocument(options.includeCurrentData),
    resolveAppIconPngBytes(),
  ]);

  const packageJson = JSON.stringify(
    {
      name: 'gaadidispatch-android',
      version: '1.0.0',
      private: true,
      description: 'GaadiDispatch Android APK Wrapper (Capacitor)',
      scripts: {
        sync: 'npx cap sync android',
        'apk:debug': 'cd android && gradlew assembleDebug',
      },
      dependencies: {
        '@capacitor/android': '^6.2.0',
        '@capacitor/core': '^6.2.0',
      },
      devDependencies: {
        '@capacitor/assets': '^3.0.5',
        '@capacitor/cli': '^6.2.0',
      },
    },
    null,
    2
  );

  const capacitorConfigJson = JSON.stringify(
    {
      appId: 'com.gaadidispatch.app',
      appName: 'GaadiDispatch',
      webDir: 'www',
      android: {
        allowMixedContent: true,
      },
      server: {
        androidScheme: 'https',
      },
    },
    null,
    2
  );

  const buildAndroidCmd = toCrlf(`@echo off
setlocal enableextensions
cd /d "%~dp0"

echo ============================================================
echo   GaadiDispatch - Android App (.apk) Builder (Capacitor)
echo ============================================================
echo.

where node >nul 2>&1
if errorlevel 1 (
  echo [ERROR] Node.js is PC par install nahi hai.
  echo Kripya https://nodejs.org se LTS Node.js install karein aur dubara chalayein.
  pause
  exit /b 1
)

if "%JAVA_HOME%"=="" (
  if exist "C:\\Program Files\\Android\\Android Studio\\jbr\\bin\\java.exe" (
    set "JAVA_HOME=C:\\Program Files\\Android\\Android Studio\\jbr"
    set "PATH=%JAVA_HOME%\\bin;%PATH%"
  )
)

where java >nul 2>&1
if errorlevel 1 (
  echo [ERROR] Java JDK 17+ ya Android Studio nahi mila.
  echo Kripya Android Studio (https://developer.android.com/studio) install karein.
  echo Ya bina Android Studio ke .apk banane ke liye README_ANDROID_APK.txt me GitHub Cloud Builder step dekhein!
  pause
  exit /b 1
)

if "%ANDROID_HOME%"=="" (
  if exist "%LOCALAPPDATA%\\Android\\Sdk" (
    set "ANDROID_HOME=%LOCALAPPDATA%\\Android\\Sdk"
    set "ANDROID_SDK_ROOT=%LOCALAPPDATA%\\Android\\Sdk"
  )
)

if "%ANDROID_HOME%"=="" (
  echo [ERROR] Android SDK folder nahi mila (%LOCALAPPDATA%\\Android\\Sdk).
  echo Kripya Android Studio ek baar kholkar Android SDK setup complete karein,
  echo ya bina Android Studio ke Cloud Builder (.github/workflows/build-android-apk.yml) use karein!
  pause
  exit /b 1
)

if not exist "%~dp0www\\index.html" (
  echo [ERROR] www\\index.html missing hai. App se Android APK Builder Kit dubara download karein.
  pause
  exit /b 1
)

echo [1/4] Installing Capacitor Android packages...
call npm install
if errorlevel 1 (
  echo [ERROR] npm install failed.
  pause
  exit /b 1
)

if not exist "%~dp0android" (
  echo [2/4] Creating Android Gradle project...
  call npx cap add android
  if errorlevel 1 (
    echo [ERROR] npx cap add android failed.
    pause
    exit /b 1
  )
) else (
  echo [2/4] Android folder ready.
)

if exist "%~dp0patch-android-bridge.cjs" (
  echo [2b] Attaching native Downloads/GaadiDispatch bridge...
  call node "%~dp0patch-android-bridge.cjs"
)

if exist "%~dp0assets\\icon-only.png" (
  echo [2c] Applying GaadiDispatch app icon...
  call npx @capacitor/assets generate --android >nul 2>&1
)

echo [3/4] Syncing GaadiDispatch web app into Android...
call npx cap sync android
if errorlevel 1 (
  echo [ERROR] npx cap sync android failed.
  pause
  exit /b 1
)

echo [4/4] Compiling GaadiDispatch_Android_1.0.0.apk (pehli baar 2-4 min lag sakte hain)...
pushd "%~dp0android"
call gradlew.bat assembleDebug
set "BUILD_ERR=%ERRORLEVEL%"
popd

if not "%BUILD_ERR%"=="0" (
  echo [ERROR] Gradle APK build failed.
  pause
  exit /b 1
)

if not exist "%~dp0dist-apk" mkdir "%~dp0dist-apk"
if exist "%~dp0android\\app\\build\\outputs\\apk\\debug\\app-debug.apk" (
  copy /Y "%~dp0android\\app\\build\\outputs\\apk\\debug\\app-debug.apk" "%~dp0dist-apk\\GaadiDispatch_Android_1.0.0.apk" >nul
  echo.
  echo [DONE] Android APK tayyar hai: "%~dp0dist-apk\\GaadiDispatch_Android_1.0.0.apk"
  echo Is .apk ko WhatsApp/USB se phone par bhej kar Install karein!
  start "" "%~dp0dist-apk"
) else (
  echo [WARN] APK build hui par output path standard folder me nahi mila. android\\app\\build\\outputs\\apk\\ check karein.
)
pause
`);

  const patchBridgeCjs = `const fs = require("fs");
const path = require("path");

const manifestPath = path.join("android", "app", "src", "main", "AndroidManifest.xml");
if (fs.existsSync(manifestPath)) {
  let manifest = fs.readFileSync(manifestPath, "utf8");
  const additions = [
    '    <uses-permission android:name="android.permission.CAMERA" />',
    '    <uses-permission android:name="android.permission.RECORD_AUDIO" />',
    '    <uses-feature android:name="android.hardware.camera" android:required="false" />',
    '    <uses-permission android:name="android.permission.ACCESS_NETWORK_STATE" />',
    '    <uses-permission android:name="android.permission.WRITE_EXTERNAL_STORAGE" android:maxSdkVersion="28" />'
  ].filter((line) => {
    const nameMatch = line.match(/android:name="([^"]+)"/);
    return nameMatch ? !manifest.includes(nameMatch[1]) : true;
  });
  if (additions.length > 0 && manifest.includes("<application")) {
    manifest = manifest.replace("<application", additions.join("\\n") + "\\n\\n    <application");
    fs.writeFileSync(manifestPath, manifest, "utf8");
  }
}

const filePathsXml = path.join("android", "app", "src", "main", "res", "xml", "file_paths.xml");
if (fs.existsSync(filePathsXml)) {
  let xml = fs.readFileSync(filePathsXml, "utf8");
  if (!xml.includes("<cache-path")) {
    xml = xml.replace("</paths>", '    <cache-path name="gd_cache" path="." />\\n    <external-files-path name="gd_ext_files" path="." />\\n</paths>');
    fs.writeFileSync(filePathsXml, xml, "utf8");
  }
}

const javaPath = path.join("android", "app", "src", "main", "java", "com", "gaadidispatch", "app", "MainActivity.java");
fs.mkdirSync(path.dirname(javaPath), { recursive: true });
fs.writeFileSync(javaPath, [
  "package com.gaadidispatch.app;",
  "",
  "import android.Manifest;",
  "import android.content.ContentResolver;",
  "import android.content.ContentValues;",
  "import android.content.Context;",
  "import android.content.Intent;",
  "import android.content.pm.PackageManager;",
  "import android.net.Uri;",
  "import android.os.Build;",
  "import android.os.Bundle;",
  "import android.os.Environment;",
  "import android.print.PrintAttributes;",
  "import android.print.PrintManager;",
  "import android.provider.MediaStore;",
  "import android.util.Base64;",
  "import android.webkit.JavascriptInterface;",
  "import android.webkit.WebView;",
  "import android.widget.Toast;",
  "import androidx.activity.OnBackPressedCallback;",
  "import androidx.core.app.ActivityCompat;",
  "import androidx.core.content.ContextCompat;",
  "import androidx.core.content.FileProvider;",
  "import com.getcapacitor.BridgeActivity;",
  "import java.io.File;",
  "import java.io.FileOutputStream;",
  "import java.io.OutputStream;",
  "",
  "public class MainActivity extends BridgeActivity {",
  "  private boolean gaadiBridgeAttached = false;",
  "  private boolean bridgeReloadChecked = false;",
  "  private Uri lastSavedUri = null;",
  "  private String lastSavedMime = \\"application/octet-stream\\";",
  "  private long lastBackPressMs = 0L;",
  "",
  "  @Override",
  "  public void onCreate(Bundle savedInstanceState) {",
  "    super.onCreate(savedInstanceState);",
  "    attachGaadiBridge();",
  "    getOnBackPressedDispatcher().addCallback(this, new OnBackPressedCallback(true) {",
  "      @Override",
  "      public void handleOnBackPressed() {",
  "        if (getBridge() != null && getBridge().getWebView() != null) {",
  "          WebView wv = getBridge().getWebView();",
  "          wv.evaluateJavascript(\\"(window.__gdHandleAndroidBack ? window.__gdHandleAndroidBack() : \\\\\\"none\\\\\\")\\", value -> {",
  "            if (value != null && value.contains(\\"handled\\")) return;",
  "            if (wv.canGoBack()) { wv.goBack(); return; }",
  "            long now = System.currentTimeMillis();",
  "            if (now - lastBackPressMs < 2000L) {",
  "              moveTaskToBack(true);",
  "            } else {",
  "              lastBackPressMs = now;",
  "              Toast.makeText(MainActivity.this, \\"App band karne ke liye Back dubara dabayein\\", Toast.LENGTH_SHORT).show();",
  "            }",
  "          });",
  "        } else {",
  "          moveTaskToBack(true);",
  "        }",
  "      }",
  "    });",
  "  }",
  "",
  "  @Override",
  "  public void onStart() {",
  "    super.onStart();",
  "    attachGaadiBridge();",
  "  }",
  "",
  "  private void attachGaadiBridge() {",
  "    if (getBridge() != null && getBridge().getWebView() != null) {",
  "      WebView wv = getBridge().getWebView();",
  "      if (!gaadiBridgeAttached) {",
  "        wv.addJavascriptInterface(new GaadiDownloadBridge(), \\"GaadiAndroidBridge\\");",
  "        wv.setDownloadListener((url, userAgent, contentDisposition, mimetype, contentLength) -> {",
  "          if (url != null && !url.startsWith(\\"blob:\\")) {",
  "            try {",
  "              Intent i = new Intent(Intent.ACTION_VIEW, Uri.parse(url));",
  "              i.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK);",
  "              startActivity(i);",
  "            } catch (Exception ignored) {}",
  "          }",
  "        });",
  "        gaadiBridgeAttached = true;",
  "      }",
  "      if (!bridgeReloadChecked) {",
  "        bridgeReloadChecked = true;",
  "        wv.postDelayed(() -> {",
  "          try {",
  "            wv.evaluateJavascript(\\"typeof window.GaadiAndroidBridge\\", val -> {",
  "              if (val == null || val.contains(\\"undefined\\")) {",
  "                wv.reload();",
  "              }",
  "            });",
  "          } catch (Exception ignored) {}",
  "        }, 250);",
  "      }",
  "    }",
  "  }",
  "",
  "  private String sanitizeFileName(String fileName) {",
  "    return (fileName == null || fileName.trim().isEmpty())",
  "      ? (\\"GaadiDispatch_\\" + System.currentTimeMillis() + \\".bin\\")",
  "      : fileName.replaceAll(\\"[\\\\\\\\\\\\\\\\/:*?\\\\\\"<>|]\\", \\"_\\");",
  "  }",
  "",
  "  public class GaadiDownloadBridge {",
  "    @JavascriptInterface",
  "    public String saveBase64File(String fileName, String mimeType, String base64Data) {",
  "      try {",
  "        String safeName = sanitizeFileName(fileName);",
  "        String safeMime = (mimeType == null || mimeType.trim().isEmpty()) ? \\"application/octet-stream\\" : mimeType;",
  "        byte[] bytes = Base64.decode(base64Data, Base64.DEFAULT);",
  "        if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.Q) {",
  "          ContentValues values = new ContentValues();",
  "          values.put(MediaStore.Downloads.DISPLAY_NAME, safeName);",
  "          values.put(MediaStore.Downloads.MIME_TYPE, safeMime);",
  "          values.put(MediaStore.Downloads.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS + \\"/GaadiDispatch\\");",
  "          values.put(MediaStore.Downloads.IS_PENDING, 1);",
  "          ContentResolver resolver = getContentResolver();",
  "          Uri uri = resolver.insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, values);",
  "          if (uri == null) return \\"ERROR:MediaStore insert failed\\";",
  "          try (OutputStream out = resolver.openOutputStream(uri)) {",
  "            if (out == null) return \\"ERROR:Unable to open output stream\\";",
  "            out.write(bytes);",
  "            out.flush();",
  "          }",
  "          ContentValues done = new ContentValues();",
  "          done.put(MediaStore.Downloads.IS_PENDING, 0);",
  "          resolver.update(uri, done, null, null);",
  "          lastSavedUri = uri;",
  "          lastSavedMime = safeMime;",
  "          runOnUiThread(() -> Toast.makeText(MainActivity.this, \\"Saved: Downloads/GaadiDispatch/\\" + safeName, Toast.LENGTH_LONG).show());",
  "          return \\"Downloads/GaadiDispatch/\\" + safeName;",
  "        } else {",
  "          File dir = new File(getExternalFilesDir(Environment.DIRECTORY_DOWNLOADS), \\"GaadiDispatch\\");",
  "          if (!dir.exists()) dir.mkdirs();",
  "          File outFile = new File(dir, safeName);",
  "          try (FileOutputStream fos = new FileOutputStream(outFile)) {",
  "            fos.write(bytes);",
  "            fos.flush();",
  "          }",
  "          lastSavedUri = FileProvider.getUriForFile(MainActivity.this, getPackageName() + \\".fileprovider\\", outFile);",
  "          lastSavedMime = safeMime;",
  "          runOnUiThread(() -> Toast.makeText(MainActivity.this, \\"Saved: \\" + outFile.getAbsolutePath(), Toast.LENGTH_LONG).show());",
  "          return outFile.getAbsolutePath();",
  "        }",
  "      } catch (Exception e) {",
  "        return \\"ERROR:\\" + e.getMessage();",
  "      }",
  "    }",
  "",
  "    @JavascriptInterface",
  "    public boolean shareBase64File(String fileName, String mimeType, String base64Data, String extraText) {",
  "      try {",
  "        String safeName = sanitizeFileName(fileName);",
  "        String safeMime = (mimeType == null || mimeType.trim().isEmpty()) ? \\"application/octet-stream\\" : mimeType;",
  "        byte[] bytes = Base64.decode(base64Data, Base64.DEFAULT);",
  "        File cacheDir = new File(getCacheDir(), \\"shared\\");",
  "        if (!cacheDir.exists()) cacheDir.mkdirs();",
  "        File outFile = new File(cacheDir, safeName);",
  "        try (FileOutputStream fos = new FileOutputStream(outFile)) {",
  "          fos.write(bytes);",
  "          fos.flush();",
  "        }",
  "        Uri uri = FileProvider.getUriForFile(MainActivity.this, getPackageName() + \\".fileprovider\\", outFile);",
  "        runOnUiThread(() -> {",
  "          try {",
  "            Intent share = new Intent(Intent.ACTION_SEND);",
  "            share.setType(safeMime);",
  "            share.putExtra(Intent.EXTRA_STREAM, uri);",
  "            if (extraText != null && !extraText.isEmpty()) share.putExtra(Intent.EXTRA_TEXT, extraText);",
  "            share.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);",
  "            Intent chooser = Intent.createChooser(share, \\"Share File\\");",
  "            chooser.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK);",
  "            startActivity(chooser);",
  "          } catch (Exception ignored) {}",
  "        });",
  "        return true;",
  "      } catch (Exception e) {",
  "        return false;",
  "      }",
  "    }",
  "",
  "    @JavascriptInterface",
  "    public boolean openLastSavedFile() {",
  "      if (lastSavedUri == null) return false;",
  "      runOnUiThread(() -> {",
  "        try {",
  "          Intent intent = new Intent(Intent.ACTION_VIEW);",
  "          intent.setDataAndType(lastSavedUri, lastSavedMime);",
  "          intent.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION | Intent.FLAG_ACTIVITY_NEW_TASK);",
  "          startActivity(Intent.createChooser(intent, \\"Open File\\"));",
  "        } catch (Exception ex) {",
  "          Toast.makeText(MainActivity.this, \\"File saved in Downloads/GaadiDispatch\\", Toast.LENGTH_SHORT).show();",
  "        }",
  "      });",
  "      return true;",
  "    }",
  "",
  "    @JavascriptInterface",
  "    public boolean openExternalUrl(String url) {",
  "      if (url == null || url.trim().isEmpty()) return false;",
  "      runOnUiThread(() -> {",
  "        try {",
  "          Intent intent = new Intent(Intent.ACTION_VIEW, Uri.parse(url.trim()));",
  "          intent.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK);",
  "          startActivity(intent);",
  "        } catch (Exception ex) {",
  "          Toast.makeText(MainActivity.this, \\"App nahi mila link kholne ke liye\\", Toast.LENGTH_SHORT).show();",
  "        }",
  "      });",
  "      return true;",
  "    }",
  "",
  "    @JavascriptInterface",
  "    public void requestCameraPermission() {",
  "      runOnUiThread(() -> {",
  "        try {",
  "          if (ContextCompat.checkSelfPermission(MainActivity.this, Manifest.permission.CAMERA) != PackageManager.PERMISSION_GRANTED) {",
  "            ActivityCompat.requestPermissions(MainActivity.this, new String[]{Manifest.permission.CAMERA}, 1001);",
  "          }",
  "        } catch (Exception ignored) {}",
  "      });",
  "    }",
  "",
  "    @JavascriptInterface",
  "    public void printCurrentPage() {",
  "      runOnUiThread(() -> {",
  "        try {",
  "          if (getBridge() != null && getBridge().getWebView() != null) {",
  "            WebView wv = getBridge().getWebView();",
  "            PrintManager pm = (PrintManager) getSystemService(Context.PRINT_SERVICE);",
  "            if (pm != null) {",
  "              pm.print(\\"GaadiDispatch Document\\", wv.createPrintDocumentAdapter(\\"GaadiDispatch\\"), new PrintAttributes.Builder().build());",
  "            }",
  "          }",
  "        } catch (Exception ignored) {}",
  "      });",
  "    }",
  "",
  "    @JavascriptInterface",
  "    public String getBatteryStatusJson() {",
  "      try {",
  "        android.content.IntentFilter filter = new android.content.IntentFilter(Intent.ACTION_BATTERY_CHANGED);",
  "        Intent batteryIntent = registerReceiver(null, filter);",
  "        int level = -1;",
  "        int scale = 100;",
  "        boolean charging = false;",
  "        if (batteryIntent != null) {",
  "          level = batteryIntent.getIntExtra(android.os.BatteryManager.EXTRA_LEVEL, -1);",
  "          scale = batteryIntent.getIntExtra(android.os.BatteryManager.EXTRA_SCALE, 100);",
  "          int status = batteryIntent.getIntExtra(android.os.BatteryManager.EXTRA_STATUS, -1);",
  "          charging = status == android.os.BatteryManager.BATTERY_STATUS_CHARGING || status == android.os.BatteryManager.BATTERY_STATUS_FULL;",
  "        }",
  "        int pct = (level >= 0 && scale > 0) ? Math.round((level * 100f) / scale) : -1;",
  "        if (pct < 0) return \\"{}\\";",
  "        return \\"{\\\\\\"level\\\\\\":\\" + pct + \\",\\\\\\"charging\\\\\\":\\" + (charging ? \\"true\\" : \\"false\\") + \\"}\\";",
  "      } catch (Exception e) {",
  "        return \\"{}\\";",
  "      }",
  "    }",
  "  }",
  "}"
].join("\\n"));
`;

  const githubWorkflowYml = `name: Build GaadiDispatch Android APK

on:
  workflow_dispatch:
  push:
    branches: [ main, master ]

jobs:
  build-apk:
    runs-on: ubuntu-latest
    steps:
      - name: Checkout kit
        uses: actions/checkout@v4

      - name: Verify Capacitor files at repo root
        run: |
          if [ ! -f "package.json" ] || [ ! -f "www/index.html" ]; then
            echo "ERROR: package.json ya www/index.html repo root par nahi mile! GaadiDispatch_Android_APK_Builder folder ke ANDAR ki files root par upload karein."
            exit 1
          fi

      - name: Setup Node.js
        uses: actions/setup-node@v4
        with:
          node-version: '20'

      - name: Setup Java JDK 17
        uses: actions/setup-java@v5
        with:
          distribution: 'temurin'
          java-version: '17'

      - name: Configure preinstalled Android SDK & licenses
        run: |
          SDK_DIR="\${ANDROID_HOME:-/usr/local/lib/android/sdk}"
          echo "ANDROID_HOME=$SDK_DIR" >> "\$GITHUB_ENV"
          echo "ANDROID_SDK_ROOT=$SDK_DIR" >> "\$GITHUB_ENV"
          mkdir -p "$SDK_DIR/licenses"
          printf "24333f8a63b6825ea9c5514f83c2829b004d1fee\\nd56f5187479451eabf01fb78af6dfcb131a6481e\\n" > "$SDK_DIR/licenses/android-sdk-license"
          printf "84831b9409646a918e30573bab4c9c91346d8abd\\n" > "$SDK_DIR/licenses/android-sdk-preview-license"

      - name: Install Capacitor dependencies
        run: npm install --legacy-peer-deps --no-audit --no-fund

      - name: Add Android platform, patch Downloads bridge & sync assets
        run: |
          if [ ! -d "android" ]; then
            npx cap add android
          fi
          if [ -f "patch-android-bridge.cjs" ]; then
            node patch-android-bridge.cjs
          fi
          if [ -f "assets/icon-only.png" ]; then
            npx @capacitor/assets generate --android || true
          fi
          npx cap sync android

      - name: Build Debug APK
        run: |
          cd android
          chmod +x gradlew
          ./gradlew assembleDebug --no-daemon
          cp app/build/outputs/apk/debug/app-debug.apk ../GaadiDispatch_Android_1.0.0.apk

      - name: Upload GaadiDispatch_Android_1.0.0.apk
        uses: actions/upload-artifact@v4
        with:
          name: GaadiDispatch_Android_APK
          path: GaadiDispatch_Android_1.0.0.apk
          retention-days: 30
`;

  const readmeTxt = toCrlf(`GaadiDispatch — Android App (.apk) Builder Kit
=============================================

Is kit me aapki exact GaadiDispatch app ("www\\index.html") + Capacitor Android config
+ native Downloads/GaadiDispatch bridge shamil hai — isse bani .apk me Demand PDF/Excel
downloads seedha Phone ke "Internal Storage -> Downloads -> GaadiDispatch" folder me save
hote hain (aur SAP Fiori Browser Bots sirf PC Chrome/Edge par chalte hain).

TAREEKA 1 (Sabse Aasan — Bina APK Build Kiye Phone Me Install, 10 Seconds):
- Android phone ke Chrome me apna GaadiDispatch Web App URL kholein.
- Chrome Menu (3 dots) -> "Install App" ya "Add to Home Screen" tap karein.
- Phone me bilkul asli App icon aur full-screen app ban jayega aur updates auto aayengi!

TAREEKA 2 (Bina Android Studio Ke Cloud Me .apk Banayein — Free GitHub Actions):
- Agar aapne apna main GaadiDispatch app GitHub se connect/sync kiya hai, to GitHub repo
  ke "Actions" tab me "Build GaadiDispatch Android APK" -> "Run workflow" dabayein.
- Ya agar aap is ZIP kit ko alag GitHub repo me upload kar rahe hain (IMPORTANT):
  1. Browser se drag-drop karne par bahar wala "GaadiDispatch_Android_APK_Builder" folder
     upload NA karein — uske ANDAR ki files (package.json, capacitor.config.json, www/)
     seedha repo ke ROOT par upload karein!
  2. GitHub web upload aksar hidden ".github" folder skip kar deta hai — isliye repo par
     "Add file -> Create new file" se path likhein: .github/workflows/build-android-apk.yml
     aur is folder ki file "GITHUB_WORKFLOW_build-android-apk.yml" ka content paste karein.
  3. Phir GitHub "Actions" tab -> "Build GaadiDispatch Android APK" -> "Run workflow" dabayein!

TAREEKA 3 (Apne Windows PC Par .apk Banayein):
1. PC par Node.js LTS aur Android Studio (SDK ke saath) install karein.
2. Is folder me "BUILD_ANDROID_APK.cmd" par double-click karein.
3. Build complete hone par "dist-apk\\GaadiDispatch_Android_1.0.0.apk" ban jayegi.
4. Is .apk ko Android phone par copy karke install karein ("Install unknown apps" allow karein).
`);

  const root = 'GaadiDispatch_Android_APK_Builder';
  const entries: ZipEntryInput[] = [
    { path: `${root}/package.json`, data: packageJson },
    { path: `${root}/capacitor.config.json`, data: capacitorConfigJson },
    { path: `${root}/patch-android-bridge.cjs`, data: patchBridgeCjs },
    { path: `${root}/BUILD_ANDROID_APK.cmd`, data: buildAndroidCmd },
    { path: `${root}/README_ANDROID_APK.txt`, data: readmeTxt },
    { path: `${root}/GITHUB_WORKFLOW_build-android-apk.yml`, data: githubWorkflowYml },
    { path: `${root}/.github/workflows/build-android-apk.yml`, data: githubWorkflowYml },
    { path: `${root}/www/index.html`, data: html },
  ];

  if (iconBytes.byteLength > 100) {
    entries.push({ path: `${root}/icon.png`, data: iconBytes });
    entries.push({ path: `${root}/assets/icon-only.png`, data: iconBytes });
  }

  const blob = await createZipArchiveBlob(entries);
  const stamp = getDateStamp();
  const filename = options.includeCurrentData
    ? `GaadiDispatch_Android_APK_Builder_With_Data_${stamp}.zip`
    : `GaadiDispatch_Android_APK_Builder_Kit_${stamp}.zip`;

  triggerBlobDownload(blob, filename);

  return {
    filename,
    includedData: options.includeCurrentData,
    storageKeyCount,
    recordSummary,
    sizeBytes: blob.size,
  };
}

