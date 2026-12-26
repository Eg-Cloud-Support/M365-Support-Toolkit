/* M365 Support Toolkit — ZIP builder (no outside library) + "download several tools" logic
   File: assets/zip.js   Version: 1.3.0-preview
   Used by: downloads.html and the selection bar on tools.html.
   - Files are stored in the ZIP as-is (no compression) — scripts are small, and this is the most compatible.
   - Every text file gets a UTF-8 BOM so Arabic shows correctly in Windows PowerShell 5.1 and Notepad.
   - Only tools with status "ready" are ever added. */
(function () {
  "use strict";

  /* ---------- CRC-32 ---------- */
  var CRC_TABLE = (function () {
    var t = new Uint32Array(256);
    for (var n = 0; n < 256; n++) { var c = n; for (var k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; }
    return t;
  })();
  function crc32(bytes) {
    var c = 0xFFFFFFFF;
    for (var i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  /* ---------- Text -> bytes ---------- */
  var enc = new TextEncoder();
  function utf8(s) { return enc.encode(String(s)); }
  function withBom(text) {
    var body = utf8(String(text).replace(/^\uFEFF/, "").replace(/\r?\n/g, "\r\n"));  // Windows line endings
    var out = new Uint8Array(body.length + 3);
    out[0] = 0xEF; out[1] = 0xBB; out[2] = 0xBF; out.set(body, 3);
    return out;
  }

  /* ---------- ZIP (stored) ---------- */
  function dosTime(d) { return ((d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1)) & 0xFFFF; }
  function dosDate(d) { return (((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate()) & 0xFFFF; }

  // entries: [{ name: "folder/file.ps1", data: Uint8Array }]  ->  Blob
  function build(entries) {
    var now = new Date(), tm = dosTime(now), dt = dosDate(now);
    var parts = [], central = [], offset = 0;
    entries.forEach(function (e) {
      var name = utf8(e.name), data = e.data, crc = crc32(data);
      var h = new DataView(new ArrayBuffer(30));
      h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x0800, true);   // 0x0800 = names are UTF-8
      h.setUint16(8, 0, true); h.setUint16(10, tm, true); h.setUint16(12, dt, true);
      h.setUint32(14, crc, true); h.setUint32(18, data.length, true); h.setUint32(22, data.length, true);
      h.setUint16(26, name.length, true); h.setUint16(28, 0, true);
      parts.push(new Uint8Array(h.buffer), name, data);

      var c = new DataView(new ArrayBuffer(46));
      c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x0800, true);
      c.setUint16(10, 0, true); c.setUint16(12, tm, true); c.setUint16(14, dt, true);
      c.setUint32(16, crc, true); c.setUint32(20, data.length, true); c.setUint32(24, data.length, true);
      c.setUint16(28, name.length, true); c.setUint16(30, 0, true); c.setUint16(32, 0, true);
      c.setUint16(34, 0, true); c.setUint16(36, 0, true); c.setUint32(38, 0, true); c.setUint32(42, offset, true);
      central.push(new Uint8Array(c.buffer), name);
      offset += 30 + name.length + data.length;
    });
    var cdSize = central.reduce(function (a, p) { return a + p.length; }, 0);
    var end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true); end.setUint16(8, entries.length, true); end.setUint16(10, entries.length, true);
    end.setUint32(12, cdSize, true); end.setUint32(16, offset, true);
    return new Blob(parts.concat(central, [new Uint8Array(end.buffer)]), { type: "application/zip" });
  }

  /* ---------- Toolkit ZIP ---------- */
  var ROOT = "M365-Support-Toolkit";
  var busy = false;

  function K() { return window.M365TK; }
  function cfg() { return (K().DATA && K().DATA.config) || {}; }
  function isReady(s) { return s && s.status === "ready"; }
  function readyTools() { return K().DATA.scripts.filter(isReady); }
  function fileUrl(s) { return (cfg().scriptsBase || "") + s.file; }
  function githubUrl(s) { return "https://github.com/" + cfg().repo + "/blob/" + (cfg().branch || "main") + "/" + (s.repoPath || s.file); }
  function today() { var d = new Date(); return d.getFullYear() + "-" + ("0" + (d.getMonth() + 1)).slice(-2) + "-" + ("0" + d.getDate()).slice(-2); }
  // Folder names: English category name, safe for Windows ("Users & Sign-in" -> "Users and Sign-in")
  function folderOf(s) {
    var c = K().DATA.categories.filter(function (x) { return x.id === s.category; })[0];
    var n = c ? c.name.en : "Other";
    return n.replace(/&/g, "and").replace(/[\\\/:*?"<>|]/g, "-").replace(/\s+/g, " ").trim();
  }
  function fileName(s, fmt) { return fmt === "txt" ? s.file.replace(/\.ps1$/i, ".txt") : s.file; }
  function psq(s) { return String(s).replace(/'/g, "''"); }   // text inside '...' in PowerShell

  /* Start.ps1 / Start.txt — a menu that runs any tool in the ZIP.
     Plain ASCII, spaces only (no tabs), no blank lines inside { }, and the last line is one
     try/finally line, so it also works when copied and pasted into a PowerShell window. */
  function startScript(tools, fmt) {
    var list = tools.map(function (s) {
      return "        @{ Name = '" + psq(s.name.en) + "'; Kind = '" + (s.type === "fix" ? "Makes changes" : "Read-only") +
        "'; Path = '" + psq(folderOf(s) + "\\" + fileName(s, fmt)) + "' }";
    }).join("\r\n");
    return [
      "# M365 Support Toolkit - Start menu",
      "# Made on " + today() + " with " + tools.length + " tool(s). Site: " + (cfg().siteUrl || ""),
      "# How to run (any one of these):",
      "#   1) Right-click this file > Run with PowerShell",
      "#   2) Open this file in Notepad, copy everything, paste it into a PowerShell window",
      "# This menu only starts the tools. Each tool makes its own reports when it finishes.",
      "function Start-M365Toolkit {",
      "    $tools = @(",
      list,
      "    )",
      "    # 1) Find the toolkit folder",
      "    $root = $null",
      "    $candidates = New-Object System.Collections.Generic.List[string]",
      "    if ($PSScriptRoot) { $candidates.Add($PSScriptRoot) }",
      "    $candidates.Add((Get-Location).Path)",
      "    $dl = Join-Path $HOME 'Downloads'",
      "    $candidates.Add((Join-Path $dl '" + ROOT + "'))",
      "    if (Test-Path -LiteralPath $dl) {",
      "        Get-ChildItem -LiteralPath $dl -Directory -Filter '" + ROOT + "*' -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | ForEach-Object {",
      "            $candidates.Add($_.FullName)",
      "            $candidates.Add((Join-Path $_.FullName '" + ROOT + "'))",
      "        }",
      "    }",
      "    foreach ($c in $candidates) {",
      "        if ($c -and (Test-Path -LiteralPath (Join-Path $c $tools[0].Path))) { $root = $c; break }",
      "    }",
      "    while (-not $root) {",
      "        Write-Host ''",
      "        Write-Host 'I could not find the toolkit folder.' -ForegroundColor Yellow",
      "        Write-Host 'Drag the extracted " + ROOT + " folder into this window, then press Enter.'",
      "        $answer = Read-Host 'Folder (or Q to quit)'",
      "        if ($answer -match '^\\s*[qQ]\\s*$') { return }",
      "        $answer = $answer.Trim().Trim([char]34).Trim([char]39)",
      "        if ($answer -and (Test-Path -LiteralPath (Join-Path $answer $tools[0].Path))) { $root = $answer }",
      "    }",
      "    # 2) Menu",
      "    while ($true) {",
      "        Write-Host ''",
      "        Write-Host '=== M365 Support Toolkit ===' -ForegroundColor Cyan",
      "        Write-Host ('Folder: ' + $root) -ForegroundColor DarkGray",
      "        for ($i = 0; $i -lt $tools.Count; $i++) {",
      "            Write-Host ('  {0,2}. {1}  [{2}]' -f ($i + 1), $tools[$i].Name, $tools[$i].Kind)",
      "        }",
      "        Write-Host '   Q. Quit'",
      "        $choice = Read-Host 'Type a number and press Enter'",
      "        if ($choice -match '^\\s*[qQ]\\s*$') { return }",
      "        $n = 0",
      "        if (-not ([int]::TryParse($choice.Trim(), [ref]$n)) -or $n -lt 1 -or $n -gt $tools.Count) {",
      "            Write-Host ('Please type a number from 1 to ' + $tools.Count + ', or Q.') -ForegroundColor Yellow",
      "            continue",
      "        }",
      "        $file = Join-Path $root $tools[$n - 1].Path",
      "        if (-not (Test-Path -LiteralPath $file)) {",
      "            Write-Host ('This file is missing: ' + $file) -ForegroundColor Red",
      "            continue",
      "        }",
      "        Write-Host ('Starting: ' + $tools[$n - 1].Name) -ForegroundColor Green",
      "        try {",
      "            $code = [System.IO.File]::ReadAllText($file, [System.Text.Encoding]::UTF8)",
      "            & ([scriptblock]::Create($code))",
      "        } catch {",
      "            Write-Host ('The tool stopped with an error: ' + $_.Exception.Message) -ForegroundColor Red",
      "        }",
      "        Write-Host ''",
      "        Write-Host 'Back to the menu.' -ForegroundColor DarkGray",
      "    }",
      "}",
      "try { Start-M365Toolkit } catch { Write-Host ('Something went wrong: ' + $_.Exception.Message) -ForegroundColor Red } finally { [void](Read-Host 'Press Enter to close') }",
      ""
    ].join("\r\n");
  }

  function readme(tools, fmt) {
    var t = K().t, pick = K().pick;
    var list = tools.map(function (s) {
      return "  - " + pick(s.name).replace(/\u00A0/g, " ") + "   (" + folderOf(s) + "\\" + fileName(s, fmt) + ")";
    }).join("\r\n");
    return t("zip_readme", {
      date: today(), n: tools.length, list: list, site: cfg().siteUrl || "",
      start: fmt === "txt" ? "Start.txt" : "Start.ps1",
      run: t(fmt === "txt" ? "zip_run_txt" : "zip_run_ps1")
    }).replace(/\u00A0/g, " ");
  }

  function fetchText(s) {
    return fetch(fileUrl(s), { cache: "no-cache" }).then(function (r) {
      if (!r.ok) throw new Error("HTTP " + r.status);
      return r.text();
    });
  }

  function save(blob, name) {
    var a = document.createElement("a");
    a.href = URL.createObjectURL(blob); a.download = name;
    document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 4000);
  }

  /* Build + download.  ids = tool ids (non-ready ones are ignored).  fmt = "ps1" | "txt".
     onProgress(i, n) is called while files load.
     Resolves { name, added: [tools], failed: [tools] }.  Rejects { code: "none" | "busy" | "failed", failed } */
  function downloadTools(ids, fmt, onProgress, label) {
    fmt = fmt === "txt" ? "txt" : "ps1";
    if (busy) return Promise.reject({ code: "busy", failed: [] });
    var tools = (ids || []).map(K().scriptById).filter(isReady);
    if (!tools.length) return Promise.reject({ code: "none", failed: [] });
    busy = true;
    var done = 0, n = tools.length;
    if (onProgress) onProgress(0, n);
    return Promise.all(tools.map(function (s) {
      return fetchText(s).then(function (txt) { return { s: s, txt: txt }; }, function () { return { s: s, txt: null }; })
        .then(function (r) { done++; if (onProgress) onProgress(done, n); return r; });
    })).then(function (res) {
      var ok = res.filter(function (r) { return r.txt !== null; }), failed = res.filter(function (r) { return r.txt === null; }).map(function (r) { return r.s; });
      if (!ok.length) throw { code: "failed", failed: failed };
      var added = ok.map(function (r) { return r.s; });
      var entries = ok.map(function (r) { return { name: ROOT + "/" + folderOf(r.s) + "/" + fileName(r.s, fmt), data: withBom(r.txt) }; });
      entries.unshift(
        { name: ROOT + "/" + (fmt === "txt" ? "Start.txt" : "Start.ps1"), data: withBom(startScript(added, fmt)) },
        { name: ROOT + "/README.txt", data: withBom(readme(added, fmt)) }
      );
      var name = ROOT + "-" + (label || "tools") + "-" + today() + ".zip";
      save(build(entries), name);
      return { name: name, added: added, failed: failed };
    }).then(function (r) { busy = false; return r; }, function (e) { busy = false; throw e; });
  }

  window.M365ZIP = {
    version: "1.3.0-preview",
    build: build, crc32: crc32, withBom: withBom,
    readyTools: readyTools, githubUrl: githubUrl, folderOf: folderOf, fileName: fileName,
    startScript: startScript, readme: readme,
    downloadTools: downloadTools,
    isBusy: function () { return busy; }
  };
})();
