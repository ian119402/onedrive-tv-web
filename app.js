/* OneDrive 片庫 — LG webOS TV app
   Auth: Microsoft device-code flow (common tenant). No password on TV.
   Library/playback: Microsoft Graph + @microsoft.graph.downloadUrl.
   Pure helpers are exported for the Node test harness (tests/test_app.js). */
(function (global) {
  'use strict';

  /* Legacy containers (v1.10.0): only 9 extensions counted as
     video, so an old .rmvb/.mpg/.mts/.vob/.flv rip was not a
     playback failure — it never entered the library at all
     (probed: groupLibrary of two such episodes returned empty,
     the show simply did not exist on the TV). Old HK/CN drama
     rips are very often RMVB/MPG, camcorder files MTS, DVD
     rips VOB. .dat/.iso stay out: .dat is a generic data
     extension and .iso is a disc image, neither is a stream
     the TV can be handed. */
  var VIDEO_EXTS = ['mkv','mp4','m4v','mov','avi','ts','m2ts','webm','wmv',
    'mpg','mpeg','m2v','mts','m2t','vob','flv','f4v','rmvb','rm',
    '3gp','3gpp','ogv','asf','divx','tp','trp'];
  /* Containers handed straight to the TV's own player (LG native /
     Samsung AVPlay) instead of HTML5, which cannot decode most of
     them — same fast-handoff rule as MKV, no 6s black screen first.
     mp4/m4v/mov/ts/m2ts/webm keep the HTML5 route exactly as before. */
  var NATIVE_FIRST_EXTS = ['mkv','avi','wmv','mpg','mpeg','m2v','mts',
    'm2t','vob','flv','f4v','rmvb','rm','3gp','3gpp','ogv','asf',
    'divx','tp','trp'];
  /* SAMI .smi/.sami (the Korean fansub standard, e.g. Running Man
     packs) and MicroDVD .sub joined in v1.10.20 — before that they
     were not even collected, so those episodes had no subtitles. */
  var SUB_EXTS = ['srt','vtt','ass','ssa','smi','sami','sub',
                  'ttml','dfxp','sbv'];
  var AUTH_BASE = '/auth'; /* web build: same-origin proxy (Microsoft auth has no CORS) */
  var GRAPH = 'https://graph.microsoft.com/v1.0';
  var SCOPES = 'Files.Read offline_access openid profile';
  /* Microsoft Graph Command Line Tools public client ID (device-code, personal accounts) */
  var DEFAULT_CLIENT_ID = '14d82eec-204b-4c2f-b7e8-296a70dab67e';
  var LS = { clientId: 'odtv.clientId', refresh: 'odtv.refreshToken',
             resume: 'odtv.resume', account: 'odtv.account', meta: 'odtv.meta',
             tmdbKey: 'odtv.tmdbKey', tmdbKeyFile: 'odtv.tmdbKeyFileStamp',
             tmdbKeyStatus: 'odtv.tmdbKeyStatus', tmdbTest: 'odtv.tmdbTest',
             tmdbDiag: 'odtv.tmdbDiag',
             library: 'odtv.libraryCache',
             accounts: 'odtv.accounts',
             autoSkipIntro: 'odtv.autoSkipIntro',
             autoNext: 'odtv.autoNext',
             introSkip: 'odtv.introSkip', watchlist: 'odtv.watchlist',
             detailFocus: 'odtv.detailFocus',
             subtitles: 'odtv.subtitles', playbackSpeed: 'odtv.playbackSpeed',
             lastCrash: 'odtv.lastCrash',
             libraryPrefix: 'odtv.library.' };

  /* ---------- pure helpers (unit-tested) ---------- */
  function extOf(name) {
    var m = /\.([A-Za-z0-9]+)$/.exec(name || '');
    return m ? m[1].toLowerCase() : '';
  }
  /* Disguised extensions + content proof (v1.10.38, Adams real
     file): 人肉叉烧包2 … x265 .m11111kv is a real MKV with digits
     stuffed into the extension — his computer plays it, but
     extension-only detection meant it never entered the library
     or folder view at all. A file now counts as video when ANY
     signal proves it: known extension, digit-disguised extension
     (.m11111kv/.mkv1/.mp44 — deleting digits only must leave a
     known container, so .amkv/.mkvx/.dat1 stay out), Graph video
     facet (duration/dimensions/fourCC/bitrate), or video/* mime.
     Known non-video extensions (.dat/.iso/.txt/subtitles/audio/
     images/archives) stay out even with a facet, so a stray
     facet can never swallow a sidecar or a disc image. */
  var NON_VIDEO_EXTS = ['dat','iso','txt','zip','rar','7z','pdf','doc',
    'docx','xls','xlsx','ppt','pptx','jpg','jpeg','png','gif','webp',
    'bmp','mp3','flac','aac','m4a','wav','ogg','opus','exe','dll',
    'nfo','torrent','srt','vtt','ass','ssa','smi','sami','sub'];
  function disguisedExt(ext) {
    /* Generalised (Adams: not just five 1s — two, or other
       digits/letters inserted): the known container letters must
       appear in order inside the extension, with only inserted
       alphanumeric junk around/between them (.m11kv, .m2kv,
       .mkv123, .xmkv, .mp4abc, .m11111kv). Longest container
       wins. Two-letter containers (ts/rm/tp) only accept digit
       insertion, so .test/.assets cannot sneak in as TS. */
    if (!ext || ext.length > 12) return '';
    var best = '';
    for (var i = 0; i < VIDEO_EXTS.length; i++) {
      var known = VIDEO_EXTS[i];
      if (ext.length <= known.length ||
          ext.length > known.length + 6) continue;
      var k = 0, inserted = 0, letterInserted = false;
      for (var j = 0; j < ext.length; j++) {
        if (k < known.length && ext[j] === known[k]) k++;
        else {
          inserted++;
          if (!(ext[j] >= '0' && ext[j] <= '9')) letterInserted = true;
        }
      }
      if (k !== known.length || !inserted) continue;
      if (known.length < 3 && letterInserted) continue;
      if (known.length > best.length) best = known;
    }
    return best;
  }
  /* Last-resort content hint (v1.10.38): if Graph gives neither
     video facet nor video mime for a renamed file, a large file
     whose name carries both a release-source/resolution tag and
     a codec tag (BD1080P x265, WEB-DL H.264…) is a video rip,
     not a document. Blocked extensions (archives/docs) are
     rejected before this is ever consulted. */
  function nameLooksLikeRip(item) {
    if (!item || !(item.size >= 200 * 1024 * 1024)) return false;
    var name = String(item.name || '').toLowerCase();
    return /(1080p|2160p|720p|480p|4k|uhd|bdrip|blu-?ray|web-?dl|webrip|hdtv|dvdrip)/.test(name) &&
      /(x265|x264|hevc|h\.?265|h\.?264|av1)/.test(name);
  }
  function hasVideoFacet(item) {
    var v = item && item.video;
    return !!(v && typeof v === 'object' &&
      (v.duration > 0 || v.bitrate > 0 ||
       (v.width > 0 && v.height > 0) ||
       (typeof v.fourCC === 'string' && v.fourCC !== '')));
  }
  var MIME_CONTAINERS = { 'x-matroska': 'mkv', 'mp4': 'mp4',
    'quicktime': 'mov', 'x-m4v': 'm4v', 'x-msvideo': 'avi',
    'mp2t': 'ts', 'webm': 'webm', 'x-ms-wmv': 'wmv', 'mpeg': 'mpg',
    '3gpp': '3gp', 'x-flv': 'flv', 'ogg': 'ogv',
    'vnd.rn-realmedia': 'rmvb', 'x-ms-asf': 'asf' };
  function mimeContainer(item) {
    var mime = String((item && item.file && item.file.mimeType) || '')
      .toLowerCase();
    var m = /^video\/([a-z0-9.+-]+)/.exec(mime);
    return m ? (MIME_CONTAINERS[m[1]] || '') : '';
  }
  /* Effective container for routing/labels: real extension first,
     then the disguised form, then the mime subtype; '' when only
     the facet proves it is video (route native, label honestly). */
  function containerExt(item) {
    var ext = extOf(item && item.name);
    if (VIDEO_EXTS.indexOf(ext) >= 0) return ext;
    return disguisedExt(ext) || mimeContainer(item);
  }
  function isVideo(item) {
    if (!item || !item.file) return false;
    var ext = extOf(item.name);
    if (VIDEO_EXTS.indexOf(ext) >= 0) return true;
    if (NON_VIDEO_EXTS.indexOf(ext) >= 0) return false;
    if (disguisedExt(ext)) return true;
    if (hasVideoFacet(item)) return true;
    if (/^video\//i.test(String(item.file.mimeType || ''))) return true;
    return nameLooksLikeRip(item);
  }
  function isSubtitle(item) {
    return !!(item && item.file && SUB_EXTS.indexOf(extOf(item.name)) >= 0);
  }
  function baseName(name) { return (name || '').replace(/\.[^.]+$/, ''); }
  /* Full-width ASCII fold (v1.10.7): 第０１集 / Ｓ０１Ｅ０５ / ＥＰ０１ /
     （２０２４） used to fall out of every episode/year pattern into
     separate low-confidence movie cards (probed). Fold full-width
     letters/digits and the ideographic space to half-width before
     parsing. Punctuation is NOT folded: （】 etc. act as separators
     the patterns rely on (EP01（1080p） regressed when （ became (). */
  function foldFullWidth(s) {
    return String(s || '').replace(/[０-９Ａ-Ｚａ-ｚ　]/g, function (c) {
      return c === '　' ? ' ' :
        String.fromCharCode(c.charCodeAt(0) - 0xFEE0);
    });
  }
  function fmtSize(bytes) {
    if (!bytes && bytes !== 0) return '';
    var u = ['B','KB','MB','GB','TB'], i = 0, n = bytes;
    while (n >= 1024 && i < u.length - 1) { n /= 1024; i++; }
    return (i === 0 ? n : n.toFixed(n >= 100 ? 0 : 1)) + ' ' + u[i];
  }
  function fmtDate(iso) {
    if (!iso) return '';
    var d = new Date(iso);
    if (isNaN(d)) return '';
    function p(x) { return (x < 10 ? '0' : '') + x; }
    return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate());
  }
  function fmtTime(sec) {
    if (!isFinite(sec) || sec < 0) sec = 0;
    sec = Math.floor(sec);
    var h = Math.floor(sec / 3600), m = Math.floor((sec % 3600) / 60), s = sec % 60;
    function p(x) { return (x < 10 ? '0' : '') + x; }
    return (h ? h + ':' + p(m) : m) + ':' + p(s);
  }
  /* Shared collators (v1.10.21, efficiency): every sort used
     String.localeCompare with options, which rebuilds the ICU
     collator on EVERY comparison — probed: sorting 3000 shuffled
     titles took ~337ms and the all-same-timestamp 最近更新 row
     ~32ms per home render on desktop (TV CPU far slower), while
     one reused Intl.Collator compares ~33x faster with identical
     ordering (same locale/options). titleCompare is the
     numeric+base-sensitivity variant used for names/titles;
     pathCompare keeps the path sort's numeric-only options.
     Fallback to localeCompare only if Intl.Collator is missing. */
  var titleCollator = null, pathCollator = null;
  try {
    titleCollator = new Intl.Collator('zh-Hant',
      { numeric: true, sensitivity: 'base' });
    pathCollator = new Intl.Collator('zh-Hant', { numeric: true });
  } catch (e) { titleCollator = pathCollator = null; }
  function titleCompare(a, b) {
    a = String(a == null ? '' : a); b = String(b == null ? '' : b);
    return titleCollator ? titleCollator.compare(a, b)
      : a.localeCompare(b, 'zh-Hant',
          { numeric: true, sensitivity: 'base' });
  }
  function pathCompare(a, b) {
    a = String(a == null ? '' : a); b = String(b == null ? '' : b);
    return pathCollator ? pathCollator.compare(a, b)
      : a.localeCompare(b, 'zh-Hant', { numeric: true });
  }
  /* Sort: folders first, then videos, then others; name ascending (natural-ish). */
  function sortItems(items) {
    function rank(it) { return it && it.folder ? 0 : (isVideo(it) ? 1 : 2); }
    return (items || []).filter(function (it) {
      return it && typeof it === 'object';
    }).slice().sort(function (a, b) {
      var r = rank(a) - rank(b);
      if (r) return r;
      return titleCompare(a.name, b.name);
    });
  }
  /* Keep folders + videos (+ subtitle sidecars hidden from grid). */
  function visibleItems(items) {
    return sortItems((items || []).filter(function (it) {
      return it && typeof it === 'object' && (it.folder || isVideo(it));
    }));
  }
  /* Sidecar language preference (v1.5.4): when several subtitle
     files sit beside one video (movie.cht.srt / movie.chs.srt /
     movie.eng.srt), prefer Traditional Chinese for Adams, then
     generic Chinese, then an unlabelled sidecar, then Simplified,
     then other languages. .vtt gets a small bonus (native format,
     no conversion). Score is on the suffix after the video base. */
  function sidecarScore(subName, videoBase) {
    var b = baseName(subName).toLowerCase();
    var base = String(videoBase || '').toLowerCase();
    var suffix = b === base ? '' : b.slice(base.length);
    var score;
    if (!suffix) score = 70;
    else if (/cht|hant|zh[-_.]?(tw|hk|mo)|(^|[._\- \[(（【])tc([._\- \])）】]|$)|繁|traditional/.test(suffix))
      score = 100;
    /* 雙語 (Chinese+English in one track, v1.9.8) beats a plain
       Chinese label but not an explicit Traditional one */
    else if (/雙語|双语|bilingual/.test(suffix)) score = 85;
    else if (/chs|hans|zh[-_.]?(cn|sg)|(^|[._\- \[(（【])sc([._\- \])）】]|$)|簡|简|simplified/.test(suffix))
      score = 60;
    else if (/zh|chi|chinese|中/.test(suffix)) score = 80;
    else if (/eng|(^|[._\- \[(（【])en([._\- \])）】]|$)|kor|jpn|jap|英文|英語|韓文|日文/.test(suffix)) score = 30;
    else score = 40;
    if (extOf(subName) === 'vtt') score += 5;
    /* .ass/.ssa (v1.8.5) lose a same-language tie to .srt (plain
       text, nothing to strip) but still beat another language */
    if (extOf(subName) === 'ass' || extOf(subName) === 'ssa' ||
        extOf(subName) === 'smi' || extOf(subName) === 'sami' ||
        extOf(subName) === 'ttml' || extOf(subName) === 'dfxp' ||
        extOf(subName) === 'sbv') score -= 1;
    /* MicroDVD .sub timing is frame-based (fps guessed when the
       file does not declare it), so it loses to every timed format
       of the same language but still beats another language */
    if (extOf(subName) === 'sub') score -= 2;
    return score;
  }
  /* Sidecar name match (v1.9.8): fansub packs label the language
     with more than a dot — Show S01E01_cht.srt / -cht / [cht] /
     (繁體) / _繁體中文 all probed as findSidecar null, so those
     episodes played with no subtitles at all. A dot suffix keeps
     the old any-label rule; other separators (_ - space bracket)
     must be followed by a language tag, so a sequel/extra file
     (Movie-2.cht.srt, Movie_2024.cht.srt, S01E011_cht.srt next to
     S01E01) is never claimed as this video's subtitle. */
  function sidecarNameMatch(subBase, base) {
    if (subBase === base) return true;
    if (subBase.indexOf(base + '.') === 0) return true;
    if (subBase.indexOf(base) !== 0) return false;
    var rest = subBase.slice(base.length);
    if (!/^[._\- \[(（【]/.test(rest)) return false;
    rest = rest.replace(/^[._\- \[(（【]+/, '');
    return /^(?:english|chinese|korean|japanese|traditional|simplified|cht|chs|hant|hans|zh|chi|tc|sc|eng|en|kor|jpn|jap|bilingual|forced|sdh|cc)(?=$|[._\- \])）】&+])/.test(rest) ||
      /^(?:繁|簡|简|中|英|雙語|双语)/.test(rest);
  }
  /* Folder proximity (v1.10.33, subtitles): matching was name +
     account only, so 劇A/01.mkv picked 劇B/01.cht.srt (繁中
     language score 100) over its own 劇A/01.srt (70) — another
     show's dialogue on screen. Same folder +100, a Subs/字幕
     subfolder or the show root above a season folder +80,
     unknown path +40 (legacy/no-path items keep language order
     among themselves), unrelated folder +0. Language preference
     still decides within a tier, and proximity only reorders —
     a lone candidate from elsewhere is still used. A root-level
     subtitle gets no ancestor bonus over a deep video (it may
     belong to any show), but a subtitle below the video's own
     folder always counts as deliberately placed. */
  function itemParentSegments(item) {
    if (!item) return null;
    var fromPath = item.parentReference &&
      typeof item.parentReference.path === 'string'
      ? parentSegments(item.parentReference.path) : null;
    if (typeof item._parentPath === 'string' && item._parentPath)
      return parentSegments(item._parentPath);
    if (fromPath && fromPath.length) return fromPath;
    if (typeof item._parentPath === 'string' || fromPath) return [];
    return null;
  }
  function sidecarFolderBonus(video, sub) {
    var vId = video && video.parentReference &&
      video.parentReference.id;
    var sId = sub && sub.parentReference && sub.parentReference.id;
    if (vId && sId && vId === sId) return 100;
    var v = itemParentSegments(video), s = itemParentSegments(sub);
    if (!v || !s) return 40;
    var vl = v.map(function (x) { return x.toLowerCase(); });
    var sl = s.map(function (x) { return x.toLowerCase(); });
    function isPrefix(a, b) {
      if (a.length > b.length) return false;
      for (var i = 0; i < a.length; i++)
        if (a[i] !== b[i]) return false;
      return true;
    }
    if (vl.length === sl.length && isPrefix(vl, sl)) return 100;
    /* Subs subfolder; at the drive root every folder is a
       descendant, so there only a subtitle-named folder counts */
    if (isPrefix(vl, sl) && (vl.length ||
        /^(subs?|subtitles?|字幕)$/.test(sl[0] || ''))) return 80;
    if (sl.length && isPrefix(sl, vl)) return 80;  /* show root */
    return 0;
  }
  function findSidecar(video, siblings) {
    var base = baseName(video.name).toLowerCase();
    var found = null, best = -1;
    (siblings || []).forEach(function (it) {
      if (!isSubtitle(it)) return;
      var b = baseName(it.name).toLowerCase();
      if (sidecarNameMatch(b, base)) {
        var s = sidecarScore(it.name, base) +
          sidecarFolderBonus(video, it);
        if (s > best) { best = s; found = it; }
      }
    });
    return found;
  }
  /* Subtitle on/off preference (v1.5.4, red key): default on,
     only an explicit '0' in storage turns it off. Toggling with
     no sidecar track still flips the preference for later. */
  function subtitlesEnabled(stored) { return stored !== '0'; }
  /* Auto-next on/off (v1.10.43, playback): there was no way to
     stop the next episode auto-playing — falling asleep meant
     episodes rolled on all night and the resume point ended up
     episodes ahead. Default on (existing behaviour); only an
     explicit '0' turns it off, same rule as subtitles. Off
     still shows the next-episode card for a manual OK/green
     press, it just never counts down on its own. */
  function autoNextEnabled(stored) { return stored !== '0'; }
  function subtitleToggle(on, hasTrack) {
    var next = !on;
    return { on: next,
             mode: hasTrack ? (next ? 'showing' : 'hidden') : 'none' };
  }
  /* Buffering indicator state (v1.5.4): show on waiting/stalled/
     seeking while playing, hide once frames flow again or the
     user pauses/ends. 'keep' leaves the indicator untouched. */
  function bufferingState(eventType, paused, ended) {
    if (paused || ended) return 'hide';
    if (eventType === 'waiting' || eventType === 'stalled' ||
        eventType === 'seeking') return 'show';
    if (eventType === 'playing' || eventType === 'canplay' ||
        eventType === 'canplaythrough' || eventType === 'pause' ||
        eventType === 'ended' || eventType === 'error') return 'hide';
    return 'keep';
  }
  /* SRT -> WebVTT (v1.9.7, playback): fansub sidecars are not
     always HH:MM:SS,mmm — probed MM:SS,mmm files (and 75:20,000
     minute counts past an hour) converting to ZERO cues, so the
     episode showed no subtitles at all while the toast said
     已載入字幕. Timestamps are normalised through total seconds,
     cues with end <= start are dropped (the browser discards
     them anyway; the ASS route already did), cues are sorted by
     start like the ASS route, and <font>-style tags WebVTT does
     not know are stripped keeping b/i/u. */
  function srtToVtt(srt) {
    var text = String(srt || '').replace(/^\uFEFF/, '').replace(/\r\n?/g, '\n');
    var cues = [];
    function tsSec(h, mi, s, ms) {
      ms = (ms + '000').slice(0, 3);
      return (+(h || 0)) * 3600 + (+mi) * 60 + (+s) + (+ms) / 1000;
    }
    function tsText(sec) {
      var ms = Math.round((sec % 1) * 1000), whole = Math.floor(sec);
      if (ms === 1000) { whole += 1; ms = 0; }
      function p(x, w) { x = String(x); while (x.length < w) x = '0' + x; return x; }
      return p(Math.floor(whole / 3600), 2) + ':' +
        p(Math.floor(whole % 3600 / 60), 2) + ':' +
        p(whole % 60, 2) + '.' + p(ms, 3);
    }
    /* Line scan, not blank-line blocks (v1.10.6, subtitles):
       some fansub .srt files omit the blank line between cues
       (probed: two cues became ONE cue whose body contained the
       second cue's index + timing line, shown for the whole
       first cue and never advancing). A timing line always
       starts a new cue; a bare-number line directly before it
       is the cue index, not dialogue. Blank lines are just
       skipped, so well-formed files parse exactly as before. */
    var cur = null;
    function flushCue() {
      if (!cur) return;
      var body = cur.lines.join('\n')
        .replace(/\{\\an\d\}/g, '')
        .replace(/<(?!\/?[biu]\s*>)[^>]*>/gi, '').trim();
      if (body && cur.end > cur.start)
        cues.push({ start: cur.start, end: cur.end, text: body });
      cur = null;
    }
    text.split('\n').forEach(function (rawLine) {
      var line = rawLine.trim();
      var m = /^(?:(\d{1,3}):)?(\d{1,3}):(\d{2})[,.](\d{1,3})\s*-->\s*(?:(\d{1,3}):)?(\d{1,3}):(\d{2})[,.](\d{1,3})/.exec(line);
      if (m) {
        if (cur && cur.lines.length &&
            /^\d+$/.test(cur.lines[cur.lines.length - 1].trim()))
          cur.lines.pop();          /* next cue's index, not text */
        flushCue();
        /* invalid seconds: collect then drop on flush, so its
           body never leaks into the previous cue */
        cur = (+m[3] < 60 && +m[7] < 60)
          ? { start: tsSec(m[1], m[2], m[3], m[4]),
              end: tsSec(m[5], m[6], m[7], m[8]), lines: [] }
          : { start: 0, end: 0, lines: [] };
        return;
      }
      if (!line) return;
      if (cur) cur.lines.push(rawLine);
      /* lines before the first timing line (index/header) drop */
    });
    flushCue();
    cues.sort(function (a, b) {
      return a.start - b.start || a.end - b.end; });
    var out = ['WEBVTT', ''];
    cues.forEach(function (c) {
      out.push(tsText(c.start) + ' --> ' + tsText(c.end));
      out.push(c.text);
      out.push('');
    });
    return out.join('\n');
  }
  /* ASS/SSA sidecars (v1.8.5): fansub releases very often ship
     .ass only — before this they were not even collected as
     subtitles (probed: isSubtitle false, findSidecar null), so
     those episodes played with no subtitles at all while an
     .srt beside the same file worked. Convert the [Events]
     Dialogue lines to WebVTT: field order comes from the
     Format: line (Text is last and may contain commas, so only
     the first n-1 commas split), centisecond times become
     milliseconds, override blocks {\pos(...)}, {\fad} etc. are
     stripped, \N is a line break and \h a hard space. Comment:
     lines and vector-drawing cues ({\p1} coordinate soup) are
     dropped, never shown as gibberish. Cues are sorted by start
     (signs/lyrics tracks are often out of order in the file).
     Styling/positioning is deliberately not reproduced — plain
     readable subtitles, same as the .srt route. */
  function assTimeToVtt(t) {
    var m = /^\s*(\d+):(\d{1,2}):(\d{1,2})[.,](\d{1,3})\s*$/.exec(t || '');
    if (!m) return null;
    var ms = (m[4] + '000').slice(0, 3);
    function p(x) { x = String(+x); return x.length < 2 ? '0' + x : x; }
    return { text: p(m[1]) + ':' + p(m[2]) + ':' + p(m[3]) + '.' + ms,
             sec: (+m[1]) * 3600 + (+m[2]) * 60 + (+m[3]) + (+ms) / 1000 };
  }
  function assToVtt(ass) {
    var lines = String(ass || '').replace(/^\uFEFF/, '')
      .replace(/\r\n?/g, '\n').split('\n');
    var format = null, inEvents = false, cues = [];
    lines.forEach(function (line) {
      var sec = /^\s*\[([^\]]+)\]\s*$/.exec(line);
      if (sec) { inEvents = /^events$/i.test(sec[1].trim()); return; }
      if (!inEvents) return;
      var fm = /^\s*Format\s*:\s*(.+)$/i.exec(line);
      if (fm) {
        format = fm[1].split(',').map(function (f) {
          return f.trim().toLowerCase(); });
        return;
      }
      var dm = /^\s*Dialogue\s*:\s*(.*)$/i.exec(line);
      if (!dm) return;               /* Comment: and junk skipped */
      var fields = format && format.length
        ? format
        : ['layer', 'start', 'end', 'style', 'name', 'marginl',
           'marginr', 'marginv', 'effect', 'text'];
      var parts = [], rest = dm[1];
      for (var i = 0; i < fields.length - 1; i++) {
        var comma = rest.indexOf(',');
        if (comma < 0) { parts.push(rest); rest = ''; break; }
        parts.push(rest.slice(0, comma));
        rest = rest.slice(comma + 1);
      }
      parts.push(rest);
      var get = function (name) {
        var idx = fields.indexOf(name);
        return idx >= 0 && idx < parts.length ? parts[idx] : '';
      };
      var start = assTimeToVtt(get('start'));
      var end = assTimeToVtt(get('end'));
      if (!start || !end || end.sec <= start.sec) return;
      var raw = get('text');
      if (/\{[^}]*\\p[1-9]/.test(raw)) return;  /* drawing, not text */
      var text = raw.replace(/\{[^}]*\}/g, '')
        .replace(/\\[Nn]/g, '\n').replace(/\\h/g, ' ')
        .replace(/<(?!\/?[biu]\s*>)[^>]*>/gi, '')
        .split('\n').map(function (l) { return l.trim(); })
        .filter(Boolean).join('\n');
      if (!text) return;
      cues.push({ start: start, end: end, text: text });
    });
    cues.sort(function (a, b) {
      return a.start.sec - b.start.sec || a.end.sec - b.end.sec; });
    var out = ['WEBVTT', ''];
    cues.forEach(function (c) {
      out.push(c.start.text + ' --> ' + c.end.text);
      out.push(c.text);
      out.push('');
    });
    return out.join('\n');
  }

  function vttTs(sec) {
    var ms = Math.round((sec % 1) * 1000), whole = Math.floor(sec);
    if (ms === 1000) { whole += 1; ms = 0; }
    function p(x, w) { x = String(x); while (x.length < w) x = '0' + x; return x; }
    return p(Math.floor(whole / 3600), 2) + ':' +
      p(Math.floor(whole % 3600 / 60), 2) + ':' +
      p(whole % 60, 2) + '.' + p(ms, 3);
  }
  function cuesToVtt(cues) {
    cues.sort(function (a, b) {
      return a.start - b.start || a.end - b.end; });
    var out = ['WEBVTT', ''];
    cues.forEach(function (c) {
      out.push(vttTs(c.start) + ' --> ' + vttTs(c.end));
      out.push(c.text);
      out.push('');
    });
    return out.join('\n');
  }
  /* SAMI .smi/.sami (v1.10.20, subtitles): the Korean fansub
     standard — probed isSubtitle false / findSidecar null, so a
     Running Man episode whose only sidecar was .smi played with
     no subtitles at all. <SYNC Start=ms> opens a cue, the next
     SYNC (or a blank &nbsp; cue) closes it; multi-language files
     repeat each Start per <P Class=..>, so a Chinese class
     (ZHCC/CHT/CHS/..) wins when present, else the first class
     seen, never a mix. <br> is a line break, entities decode,
     styling tags strip keeping b/i/u. */
  function samiToVtt(sami) {
    var body = String(sami || '').replace(/^\uFEFF/, '');
    var re = /<SYNC\s+Start\s*=\s*"?(\d+)"?\s*>([\s\S]*?)(?=<SYNC\s+Start\s*=|<\/BODY>|$)/gi;
    var raw = [], m;
    while ((m = re.exec(body)) !== null) {
      var chunk = m[2];
      var cm = /<P[^>]*Class\s*=\s*"?([A-Za-z0-9_-]+)/i.exec(chunk);
      var text = chunk.replace(/<P[^>]*>/gi, '')
        .replace(/<br\s*\/?>/gi, '\n')
        .replace(/<(?!\/?[biu]\s*>)[^>]*>/gi, '')
        .replace(/&nbsp;?/gi, ' ')
        .replace(/&lt;/gi, '<').replace(/&gt;/gi, '>')
        .replace(/&quot;/gi, '"').replace(/&#(\d+);/g, function (a, n) {
          return String.fromCharCode(+n); })
        .replace(/&amp;/gi, '&')
        .split('\n').map(function (l) { return l.trim(); })
        .filter(Boolean).join('\n');
      raw.push({ start: (+m[1]) / 1000,
                 cls: cm ? cm[1].toLowerCase() : '', text: text });
    }
    if (!raw.length) return 'WEBVTT\n';
    var classes = [];
    raw.forEach(function (c) {
      if (c.cls && classes.indexOf(c.cls) < 0) classes.push(c.cls); });
    var pick = classes.filter(function (c) {
      return /zh|cht|chs|chi|cn|tw|hk|tc|sc/.test(c); })[0] ||
      classes[0] || '';
    var cues = [], open = null;
    raw.filter(function (c) { return !pick || c.cls === pick || !c.cls; })
      .forEach(function (c) {
        if (open && c.start > open.start) {
          open.end = c.start; cues.push(open);
        }
        open = c.text ? { start: c.start, text: c.text } : null;
      });
    if (open) { open.end = open.start + 4; cues.push(open); }
    return cuesToVtt(cues.filter(function (c) { return c.end > c.start; }));
  }
  /* MicroDVD .sub (v1.10.20, subtitles): {startFrame}{endFrame}
     text with | line breaks — also not collected before. A
     {1}{1}fps first line declares the frame rate; without one
     23.976 (the common film rate) is assumed, which is why .sub
     loses a same-language tie to timed formats. Style codes
     ({Y:i}, {C:$...}) strip. A binary VobSub .sub has no
     MicroDVD lines and yields no cues, never junk text. */
  function microDvdToVtt(sub) {
    var fps = 23.976, cues = [];
    String(sub || '').replace(/^\uFEFF/, '').split(/\r\n?|\n/)
      .forEach(function (line) {
        var m = /^\{(\d+)\}\{(\d+)\}(.*)$/.exec(line.trim());
        if (!m) return;
        var text = m[3].trim();
        if (+m[1] === 1 && +m[2] === 1 && /^\d+(\.\d+)?$/.test(text)) {
          var declared = parseFloat(text);
          if (declared >= 10 && declared <= 60) fps = declared;
          return;
        }
        text = text.replace(/\{[A-Za-z]:[^}]*\}/g, '')
          .split('|').map(function (l) { return l.trim(); })
          .filter(Boolean).join('\n');
        if (!text || +m[2] <= +m[1]) return;
        cues.push({ start: (+m[1]) / fps, end: (+m[2]) / fps,
                    text: text });
      });
    return cuesToVtt(cues);
  }
  /* TTML/DFXP + SBV sidecars (v1.10.41, subtitles): streaming
     rips ship .ttml/.dfxp (Netflix/Disney) and YouTube downloads
     .sbv — probed isSubtitle false / findSidecar null for all
     three, and subtitleToVtt passed the raw XML/CSV through,
     which the WebVTT parser rejects wholesale: no subtitles.
     TTML <p begin/end/dur> converts with clock, offset (1.5s,
     500ms) and frame (HH:MM:SS:FF at ttp:frameRate, default 30)
     times, <div begin> offsets honoured, <br/> a line break,
     span styling stripped, entities decoded; a cue with no
     end runs to the next cue (or +4s). SBV timing lines are
     H:MM:SS.mmm,H:MM:SS.mmm with plain text under them. Both
     lose a same-language tie to .srt (conversion drops styling/
     positioning) but still beat another language. */
  function ttmlTimeSec(t, fps, tickRate) {
    t = String(t || '').trim();
    var m = /^(\d+(?:\.\d+)?)(h|ms|m|s|f|t)$/.exec(t);
    if (m) {
      var v = parseFloat(m[1]);
      if (m[2] === 'h') return v * 3600;
      if (m[2] === 'm') return v * 60;
      if (m[2] === 's') return v;
      if (m[2] === 'ms') return v / 1000;
      if (m[2] === 'f') return v / fps;
      return v / tickRate;
    }
    m = /^(?:(\d+):)?(\d{1,2}):(\d{1,2})(?:[.:](\d+))?$/.exec(t);
    if (!m) return null;
    var sec = (+(m[1] || 0)) * 3600 + (+m[2]) * 60 + (+m[3]);
    if (m[4] !== undefined) {
      /* HH:MM:SS:FF is frames; HH:MM:SS.mmm is a fraction —
         the separator in the matched text tells them apart */
      if (t.charAt(t.length - m[4].length - 1) === ':')
        sec += (+m[4]) / fps;
      else sec += parseFloat('0.' + m[4]);
    }
    return sec;
  }
  function ttmlToVtt(ttml) {
    var body = String(ttml || '').replace(/^\uFEFF/, '');
    var fpsM = /frameRate\s*=\s*"([\d.]+)"/.exec(body);
    var fps = fpsM && +fpsM[1] >= 10 && +fpsM[1] <= 120
      ? +fpsM[1] : 30;
    var tickM = /tickRate\s*=\s*"(\d+)"/.exec(body);
    var tickRate = tickM && +tickM[1] > 0 ? +tickM[1] : 1;
    function attr(tag, name) {
      var m = new RegExp('(?:^|\\s)' + name +
        '\\s*=\\s*"([^"]*)"').exec(tag);
      return m ? m[1] : null;
    }
    var cues = [], offsets = [0];
    var re = /<div\b([^>]*)>|<\/div\s*>|<p\b([^>]*)>([\s\S]*?)<\/p\s*>/gi;
    var m;
    while ((m = re.exec(body)) !== null) {
      if (m[0].charAt(1) === '/') {
        if (offsets.length > 1) offsets.pop();
        continue;
      }
      var base = offsets[offsets.length - 1];
      if (m[1] !== undefined) {           /* <div ...> */
        var db = ttmlTimeSec(attr(m[1], 'begin'), fps, tickRate);
        offsets.push(base + (db || 0));
        continue;
      }
      var begin = ttmlTimeSec(attr(m[2], 'begin'), fps, tickRate);
      if (begin === null) continue;
      var end = ttmlTimeSec(attr(m[2], 'end'), fps, tickRate);
      var dur = ttmlTimeSec(attr(m[2], 'dur'), fps, tickRate);
      var start = base + begin;
      var stop = end !== null ? base + end
        : (dur !== null ? start + dur : null);
      var text = m[3].replace(/<br\s*\/?>/gi, '\n')
        .replace(/<[^>]*>/g, '')
        .replace(/&nbsp;?/gi, ' ')
        .replace(/&lt;/gi, '<').replace(/&gt;/gi, '>')
        .replace(/&quot;/gi, '"').replace(/&apos;/gi, "'")
        .replace(/&#(\d+);/g, function (a, n) {
          return String.fromCharCode(+n); })
        .replace(/&#x([0-9a-f]+);/gi, function (a, n) {
          return String.fromCharCode(parseInt(n, 16)); })
        .replace(/&amp;/gi, '&')
        .split('\n').map(function (l) {
          return l.replace(/\s+/g, ' ').trim(); })
        .filter(Boolean).join('\n');
      if (text) cues.push({ start: start, end: stop, text: text });
    }
    cues.sort(function (a, b) { return a.start - b.start; });
    cues.forEach(function (c, i) {
      if (c.end === null)
        c.end = i + 1 < cues.length && cues[i + 1].start > c.start
          ? cues[i + 1].start : c.start + 4;
    });
    return cuesToVtt(cues.filter(function (c) {
      return c.end > c.start; }));
  }
  function sbvToVtt(sbv) {
    var cues = [], cur = null;
    function flush() {
      if (!cur) return;
      var text = cur.lines.join('\n')
        .replace(/<(?!\/?[biu]\s*>)[^>]*>/gi, '').trim();
      if (text && cur.end > cur.start)
        cues.push({ start: cur.start, end: cur.end, text: text });
      cur = null;
    }
    String(sbv || '').replace(/^\uFEFF/, '').replace(/\r\n?/g, '\n')
      .split('\n').forEach(function (line) {
        var m = /^(\d+):(\d{2}):(\d{2})\.(\d{1,3}),(\d+):(\d{2}):(\d{2})\.(\d{1,3})\s*$/
          .exec(line.trim());
        if (m) {
          flush();
          function sec(h, mi, s2, ms) {
            return (+h) * 3600 + (+mi) * 60 + (+s2) +
              (+((ms + '000').slice(0, 3))) / 1000;
          }
          cur = { start: sec(m[1], m[2], m[3], m[4]),
                  end: sec(m[5], m[6], m[7], m[8]), lines: [] };
          return;
        }
        if (!line.trim()) { flush(); return; }
        if (cur) cur.lines.push(line);
      });
    flush();
    return cuesToVtt(cues);
  }
  /* One conversion entry point for the player (v1.9.7): trust
     the CONTENT over the extension — probed a .vtt whose body
     was really SRT (comma timestamps, no WEBVTT header) passing
     through untouched, which the browser's WebVTT parser
     rejects wholesale: no subtitles at all. A real WEBVTT body
     passes through exact under any name; ASS dialogue under a
     .srt name and SRT cues under a .vtt/.ass name convert by
     content; a headerless dot-timestamp .vtt just gains the
     missing WEBVTT header, keeping its cue settings. */
  function subtitleToVtt(name, text) {
    var ext = extOf(name);
    var raw = String(text || '');
    var body = raw.replace(/^\uFEFF/, '');
    if (/^WEBVTT\b/.test(body)) return body;
    if (/<SAMI[\s>]/i.test(body) || /<SYNC\s+Start\s*=/i.test(body))
      return samiToVtt(body);
    if (/^\{\d+\}\{\d+\}/m.test(body)) return microDvdToVtt(body);
    if (/<tt[\s>]/i.test(body) ||
        /www\.w3\.org\/ns\/ttml/i.test(body))
      return ttmlToVtt(body);
    if (/^\d+:\d{2}:\d{2}\.\d{1,3},\d+:\d{2}:\d{2}\.\d{1,3}\s*$/m
          .test(body))
      return sbvToVtt(body);
    if (ext === 'ttml' || ext === 'dfxp') return ttmlToVtt(body);
    if (ext === 'sbv') return sbvToVtt(body);
    if (ext === 'smi' || ext === 'sami') return samiToVtt(body);
    if (ext === 'sub') return microDvdToVtt(body);
    if (/\[Events\]/i.test(body) || /^\s*Dialogue\s*:/im.test(body))
      return assToVtt(body);
    if (ext === 'ass' || ext === 'ssa') {
      /* misnamed SRT inside an .ass falls through to srtToVtt */
      if (!/,\d{1,3}\s*-->/.test(body)) return assToVtt(body);
    }
    if (ext === 'srt' || /,\d{1,3}\s*-->/.test(body))
      return srtToVtt(body);
    if (/\d{1,3}:\d{2}(?::\d{2})?\.\d{1,3}\s*-->/.test(body))
      return 'WEBVTT\n\n' + body.replace(/^\s+/, '');
    return raw;
  }
  /* Subtitle bytes -> text (v1.9.2): sidecars were read with
     Response.text(), which always decodes UTF-8 — but Chinese
     fansub .srt/.ass files are very often Big5 （繁） or GBK （簡）,
     and Windows tools save UTF-16. Probed: a Big5 cue came out
     with 32 replacement chars, GBK 41, UTF-16 even broke the
     timestamp lines (NUL between every character), so those
     episodes showed garbled subtitles or none. Now: BOM sniff
     (UTF-8/16LE/16BE), NUL-pattern sniff for BOM-less UTF-16,
     strict UTF-8 next (the common modern case, exact), and only
     then a scored pick among Big5 / GB18030 / Shift_JIS /
     EUC-KR / windows-1252 — common Chinese characters score
     high, replacement/private-use/control chars and wrong-decode
     artifacts (bopomofo, halfwidth kana) score low. A language
     hint in the sidecar name (.cht/.tc/繁 -> Big5, .chs/.sc/簡
     -> GB18030, the same tags sidecarScore reads) breaks ties.
     No TextDecoder (very old engine): ASCII survives, which at
     least keeps timestamps parseable. */
  var SUB_COMMON_ZH = '的一是了我不人在他有這個上們來到時大地面為子中' +
    '你說生國年著就那和要她出也得裡後自以會家可下而過天去能對小多然於' +
    '心學麼之都好看起發當沒成只如事把還用第樣道想作種開美總從無情己面' +
    '最女但現前些所同日手又行意動方期它頭經長兒回位分愛老因很給名法間' +
    '斯知世什兩次使身者被高已親其進此話常與活正感見明問力理爾點文定本' +
    '條这们来时国着个为说还进过现点开从无总长头经儿回位爱给间知两话与' +
    '见问尔么么么么';
  function subtitleDecodeScore(text) {
    var score = 0;
    for (var i = 0; i < text.length; i++) {
      var c = text.charCodeAt(i), ch = text.charAt(i);
      if (SUB_COMMON_ZH.indexOf(ch) >= 0) score += 4;
      else if (c >= 0x4e00 && c <= 0x9fff) score += 0.5;
      else if (c >= 0x3040 && c <= 0x30ff) score += 2;   /* kana */
      else if (c >= 0xac00 && c <= 0xd7a3) score += 2;   /* hangul */
      else if (c >= 0xc0 && c <= 0x24f) score += 1;      /* latin ext */
      else if (c === 0xfffd || (c >= 0xe000 && c <= 0xf8ff))
        score -= 8;
      else if (c >= 0x3100 && c <= 0x312f) score -= 2;   /* bopomofo */
      else if (c >= 0xff61 && c <= 0xff9f) score -= 2;   /* halfwidth */
      else if (c < 0x20 && ch !== '\n' && ch !== '\r' && ch !== '\t')
        score -= 8;
    }
    return score;
  }
  function decodeSubtitleBytes(bytes, name) {
    var b = bytes instanceof Uint8Array ? bytes
      : new Uint8Array(bytes || []);
    if (!b.length) return '';
    if (typeof TextDecoder === 'undefined') {
      var ascii = '';
      for (var i = 0; i < b.length; i++)
        ascii += String.fromCharCode(b[i] < 0x80 ? b[i] : 0xfffd);
      return ascii;
    }
    function dec(label, fatal) {
      return new TextDecoder(label, { fatal: !!fatal }).decode(b);
    }
    try {
      if (b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf)
        return dec('utf-8');
      if (b[0] === 0xff && b[1] === 0xfe) return dec('utf-16le');
      if (b[0] === 0xfe && b[1] === 0xff) return dec('utf-16be');
      /* BOM-less UTF-16: NULs on one side of every pair. Strict
         UTF-8 would "succeed" on it (NUL is valid UTF-8) and
         leave a NUL between every character. */
      var pairs = Math.min(1000, Math.floor(b.length / 2));
      if (pairs >= 20) {
        var evenNul = 0, oddNul = 0;
        for (var p = 0; p < pairs; p++) {
          if (b[p * 2] === 0) evenNul++;
          if (b[p * 2 + 1] === 0) oddNul++;
        }
        if (oddNul > pairs * 0.3 && evenNul < pairs * 0.05)
          return dec('utf-16le');
        if (evenNul > pairs * 0.3 && oddNul < pairs * 0.05)
          return dec('utf-16be');
      }
      return dec('utf-8', true);
    } catch (e) { /* not UTF-8: fall through to scored legacy pick */ }
    var hint = String(name || '').toLowerCase();
    var bonus = Math.max(8, b.length * 0.05);
    var best = null, bestScore = -Infinity;
    ['big5', 'gb18030', 'shift_jis', 'euc-kr', 'windows-1252']
      .forEach(function (label) {
        var text;
        try { text = dec(label); } catch (e) { return; }
        var score = subtitleDecodeScore(text);
        if (label === 'big5' &&
            /cht|hant|zh[-_.]?(tw|hk|mo)|(^|[._\- \[(（【])tc([._\- \])）】]|$)|繁/
              .test(hint)) score += bonus;
        if (label === 'gb18030' &&
            /chs|hans|zh[-_.]?(cn|sg)|(^|[._\- \[(（【])sc([._\- \])）】]|$)|簡|简/
              .test(hint)) score += bonus;
        if (score > bestScore) { bestScore = score; best = text; }
      });
    return best != null ? best : dec('utf-8');
  }
  /* Resume store shape: {fileId: {t: seconds, d: duration, at: epochMs,
     done?: 1}} — done entries are kept (v1.9.0) so the UI can mark
     watched episodes/movies; resumeDecision still returns 0 for them,
     so continue-watching and rewatch-from-start are unchanged. */
  function resumeDecision(entry, duration) {
    /* v1.10.27: a torn entry ({t:'x'}) used to return the truthy
       string 'x' as the resume point */
    var t = entry ? +entry.t : 0;
    if (!isFinite(t) || t <= 0 || entry.done) return 0;
    var d = +(duration || entry.d) || 0;
    if (t < 20) return 0;
    if (d && t > d - 30) return 0;      /* basically finished */
    if (d && t / d > 0.95) return 0;
    return t;
  }
  /* Watched state for display (v1.9.0, interface): before, finishing
     a title deleted its resume entry, so a watched episode/movie was
     indistinguishable from an unwatched one on the detail page (no
     tick, play button always said 播放). Pure: 'done' (explicit flag,
     or a legacy near-end entry), 'progress' with pct, else 'none'.
     A short clip stopped in its last 30s but under 90% is NOT done —
     resumeDecision discards it as basically-finished, but labelling
     58% of a 1-minute clip 已睇完 would be wrong. */
  function watchedState(entry) {
    var t = entry ? +entry.t : 0;
    if (!isFinite(t) || t <= 0) return { kind: 'none', pct: 0 };
    var d = +entry.d || 0;
    var pct = d ? Math.min(100, Math.round(t / d * 100)) : 0;
    if (entry.done) return { kind: 'done', pct: 100 };
    if (resumeDecision(entry, d)) return { kind: 'progress', pct: pct };
    if (d && t >= 20 && pct >= 90 &&
        (t > d - 30 || t / d > 0.95))
      return { kind: 'done', pct: 100 };
    return { kind: 'none', pct: 0 };
  }
  /* Home-card watch label (v1.10.10, interface): detail and folder
     grid showed 已睇完/睇咗 %, but home entry tiles (category/劇集/
     電影/最近更新 rows) showed nothing — a finished film and an
     untouched one looked identical unless it sat in 繼續睇. Pure:
     {label, pct} for the card meta line + progress bar; unwatched
     is {label:'', pct:0} so those cards render exactly as before.
     Series count finished episodes (specials excluded when regular
     episodes exist, so an unwatched special never blocks the tick);
     nothing finished yet shows the latest in-progress episode. */
  function entryWatchInfo(entry, store) {
    var none = { label: '', pct: 0 };
    if (!entry || !store) return none;
    if (entry.type === 'series') {
      var eps = (entry.episodes || []).filter(function (r) {
        return r && r.item;
      });
      var regular = eps.filter(function (r) { return r.season !== 0; });
      if (regular.length) eps = regular;
      if (!eps.length) return none;
      var done = 0, latest = null, lastWatchAt = 0, fresh = 0;
      eps.forEach(function (r) {
        var res = findResume(store, r.item);
        var w = watchedState(res);
        if (res && +res.at > lastWatchAt) lastWatchAt = +res.at;
        if (w.kind === 'done') done++;
        else if (w.kind === 'progress' &&
            (!latest || (res.at || 0) >= latest.at))
          latest = { pct: w.pct, at: res.at || 0 };
      });
      /* v1.10.44 (interface): an unwatched episode whose file
         landed after the last watch activity is a NEW episode,
         but the card only said 睇咗 X/Y 集 — indistinguishable
         from a backlog sitting there since before he started.
         Flag it (有新集 / 有N集新). Needs a real last-watch time:
         legacy entries without at stay quiet, never-watched
         series keep no label, specials already excluded above,
         junk/missing file dates never flag. */
      if (lastWatchAt > 0) eps.forEach(function (r) {
        if (watchedState(findResume(store, r.item)).kind !== 'none')
          return;
        var landed = Date.parse(
          (r.item && r.item.lastModifiedDateTime) || '') || 0;
        if (landed > lastWatchAt) fresh++;
      });
      var freshLabel = fresh === 1 ? ' · 有新集'
        : (fresh > 1 ? ' · 有' + fresh + '集新' : '');
      if (done >= eps.length) return { label: '✓ 已睇完', pct: 100 };
      if (done > 0) return { label: '睇咗 ' + done + '/' + eps.length +
        ' 集' + freshLabel,
        pct: Math.round(done / eps.length * 100) };
      if (latest) return { label: '睇緊 ' + latest.pct + '%' +
        freshLabel, pct: latest.pct };
      return none;
    }
    if (!entry.item) return none;
    var w2 = watchedState(findResume(store, entry.item));
    if (w2.kind === 'done') return { label: '✓ 已睇完', pct: 100 };
    if (w2.kind === 'progress')
      return { label: '睇咗 ' + w2.pct + '%', pct: w2.pct };
    return none;
  }
  /* What saveResume should store for a position report (v1.9.0):
     returns the entry to keep, or null to delete. Finishing (>=90%
     and inside resumeDecision's finished zone) now stores done:1
     instead of deleting; a mid-rewatch report clears the flag back
     to progress; stopping in the first 20s keeps whatever was there
     (a done tick survives an accidental open); the short-clip
     last-30s-under-90% case still deletes, unless already done. */
  function nextResumeEntry(prev, t, d, at) {
    t = Math.floor(t || 0); d = Math.floor(d || 0);
    if (t < 20) return prev || null;
    if (!resumeDecision({ t: t, d: d }, d)) {
      if (d && t / d >= 0.9)
        return { t: t, d: d, at: at, done: 1 };
      return (prev && prev.done) ? prev : null;
    }
    return { t: t, d: d, at: at };
  }
  /* Resume-store sanitiser (v1.10.27, stability): the library cache
     got one in v1.10.5 but the resume store never did — one torn
     entry (null for a title still in the library) threw inside
     buildHomeRows reading store[id].d and blanked the home page,
     and junk t values flowed into continue-watching. Only entries
     with a finite t>0 survive (numeric strings from old shapes
     coerce; d/at default 0; the done tick is kept); the rest of
     the store opens normally. Applied once on load via
     cachedJsonStore's sanitiser and again in pruneResume, so a
     save can never re-persist a torn entry. */
  function sanitizeResumeStore(store) {
    var out = {};
    if (!store || typeof store !== 'object' || Array.isArray(store))
      return out;
    Object.keys(store).forEach(function (k) {
      var e = store[k];
      if (!k || !e || typeof e !== 'object' || Array.isArray(e)) return;
      var t = +e.t;
      if (!isFinite(t) || t <= 0) return;
      var d = +e.d, at = +e.at;
      var rec = { t: t, d: isFinite(d) && d > 0 ? d : 0,
                  at: isFinite(at) && at > 0 ? at : 0 };
      if (e.done) rec.done = 1;
      out[k] = rec;
    });
    return out;
  }
  function pruneResume(store, max) {
    store = sanitizeResumeStore(store);
    var keys = Object.keys(store);
    if (keys.length <= (max || 300)) return store;
    keys.sort(function (a, b) {
      return ((store[b] && store[b].at) || 0) -
        ((store[a] && store[a].at) || 0); });
    var out = {};
    keys.slice(0, max || 300).forEach(function (k) { out[k] = store[k]; });
    return out;
  }
  /* Channel-key paging in long lists (v1.10.36, interface):
     CH+/CH- paged home rows (v1.10.30) and set playback speed,
     but were dead keys in every other long list — probed: a
     600-file folder grid CH+ stayed at 0 (ff only jumps 3 rows =
     15 tiles, so the end took 40 presses), an 800-episode detail
     list CH+ changed nothing (right = +10), and the 64-item
     category menu CH+ stayed at 0. CH now jumps a big page in
     each: grid 10 rows, category menu one visible screen,
     episode list 50, season tabs 10 — clamped at both ends,
     a no-op where it would fall through to another control
     (watchlist/movie), held CH repeats like home. Player CH
     speed and colour keys untouched. */
  var GRID_CHANNEL_ROWS = 10;
  function gridMove(index, count, cols, key) {
    if (count <= 0) return 0;
    var i = index;
    if (key === 'left') i = Math.max(0, i - 1);
    else if (key === 'right') i = Math.min(count - 1, i + 1);
    else if (key === 'up') i = Math.max(0, i - cols);
    else if (key === 'down') i = Math.min(count - 1, i + cols);
    /* ff/rw jump one screen (3 visible rows) in a long folder (v1.6.7) */
    else if (key === 'ff') i = Math.min(count - 1, i + cols * 3);
    else if (key === 'rw') i = Math.max(0, i - cols * 3);
    /* CH+/CH- jump 10 rows in a long folder (v1.10.36) */
    else if (key === 'speedup')
      i = Math.min(count - 1, i + cols * GRID_CHANNEL_ROWS);
    else if (key === 'speeddown')
      i = Math.max(0, i - cols * GRID_CHANNEL_ROWS);
    return i;
  }
  function formEncode(obj) {
    return Object.keys(obj).map(function (k) {
      return encodeURIComponent(k) + '=' + encodeURIComponent(obj[k]);
    }).join('&');
  }
  /* Device-code poll result classification (pure, tested). */
  function pollOutcome(status, body) {
    if (status === 200 && body && body.access_token) return { type: 'ok', token: body };
    var err = body && body.error;
    if (err === 'authorization_pending') return { type: 'pending' };
    if (err === 'slow_down') return { type: 'slow_down' };
    if (err === 'expired_token') return { type: 'expired' };
    if (err === 'authorization_declined' || err === 'access_denied') return { type: 'declined' };
    return { type: 'error', error: err || ('HTTP ' + status),
             description: (body && body.error_description) || '' };
  }
  function thumbUrl(item) {
    try {
      var t = item.thumbnails && item.thumbnails[0];
      if (!t) return '';
      return (t.large && t.large.url) || (t.medium && t.medium.url) ||
             (t.small && t.small.url) || '';
    } catch (e) { return ''; }
  }
  function searchQueryUrl(q) {
    return GRAPH + "/me/drive/root/search(q='" +
      encodeURIComponent(String(q).replace(/'/g, "''")) +
      "')?$top=200&$select=id,name,size,lastModifiedDateTime,file,folder,video,parentReference,@microsoft.graph.downloadUrl&$expand=thumbnails";
  }
  function childrenUrl(folderId) {
    var base = folderId
      ? GRAPH + '/me/drive/items/' + encodeURIComponent(folderId) + '/children'
      : GRAPH + '/me/drive/root/children';
    return base + '?$top=200&$select=id,name,size,lastModifiedDateTime,file,folder,video,parentReference,@microsoft.graph.downloadUrl&$expand=thumbnails';
  }


  /* ---------- filename parsing / library grouping (pure, tested) ---------- */
  var QUALITY_TAGS = { '1080p':1,'720p':1,'2160p':1,'480p':1,'4k':1,'8k':1,'uhd':1,
    'web':1,'webdl':1,'webrip':1,'bluray':1,'blu':1,'ray':1,'bdrip':1,'brrip':1,
    'hdtv':1,'dvdrip':1,'hdrip':1,'cam':1,'ts':1,'h265':1,'x265':1,'h264':1,
    'x264':1,'hevc':1,'avc':1,'aac':1,'aac2':1,'ac3':1,'dts':1,'mp3':1,'flac':1,
    'atmos':1,'truehd':1,'hdr':1,'hdr10':1,'dv':1,'dolby':1,'vision':1,'10bit':1,
    'remux':1,'proper':1,'repack':1,'extended':1,'uncut':1,'internal':1,'limited':1,
    'multi':1,'subbed':1,'中字':1,'繁體':1,'繁体':1,'简体':1,'簡體':1,'国语':1,'國語':1,'粤语':1,'粵語':1,'双语':1,'雙語':1,'中英':1,'字幕':1,'dubbed':1,'chs':1,'cht':1,'eng':1,'amzn':1,'nf':1,
    'dsnp':1,'hmax':1,'atvp':1,'mytvsuper':1,'5.1':1,'7.1':1,'2.0':1,'dd5':1,'ddp5':1 };
  function cnNumber(str) {
    var digits = { '零':0,'一':1,'二':2,'兩':2,'三':3,'四':4,'五':5,'六':6,'七':7,'八':8,'九':9 };
    if (/^\d+$/.test(str)) return parseInt(str, 10);
    var total = 0, cur = 0, seen = false;
    for (var i = 0; i < str.length; i++) {
      var c = str[i];
      if (digits[c] != null) { cur = digits[c]; seen = true; }
      else if (c === '十') { total += (cur || 1) * 10; cur = 0; seen = true; }
      else if (c === '百') { total += (cur || 1) * 100; cur = 0; seen = true; }
      /* 廿/卅 are whole tens (第廿一集 = 21, 第卅二集 = 32) (v1.8.3) */
      else if (c === '廿') { total += 20; cur = 0; seen = true; }
      else if (c === '卅') { total += 30; cur = 0; seen = true; }
      else return null;
    }
    return seen ? total + cur : null;
  }
  /* Edition tags (v1.7.9): "Blade.Runner.Directors.Cut.1982",
     "Alien Theatrical Cut 1979", "某電影 導演剪輯版 2020" kept the
     edition inside the title (only Extended/Uncut were quality
     tags), so TMDB search went out as "Blade Runner Directors
     Cut" — similarity to "Blade Runner" ~0.46, under the match
     threshold, poster lost. The edition is stripped from the
     title but kept as a label: different cuts stay separate
     cards (never merged into one bigger file), distinguished by
     the label on the card/detail meta line. A phrase that IS the
     title ("The Final Cut", "Directors Cut" alone) is kept. */
  var EDITION_PATTERNS = [
    [/director'?s?\s+cut/i, '導演剪輯版'],
    [/theatrical\s+(?:cut|edition|version)/i, '戲院版'],
    [/extended\s+(?:cut|edition|version)/i, '加長版'],
    [/final\s+cut/i, '最終剪輯版'],
    [/ultimate\s+(?:cut|edition)/i, '終極版'],
    [/anniversary\s+edition/i, '周年紀念版'],
    [/special\s+edition/i, '特別版'],
    [/collector'?s?\s+edition/i, '珍藏版'],
    [/definitive\s+edition/i, '定本版'],
    [/complete\s+edition/i, '完整版'],
    [/international\s+(?:cut|edition|version)/i, '國際版'],
    [/european\s+cut/i, '歐洲版'],
    [/unrated\s+(?:cut|edition|version)/i, '未分級版'],
    [/remastered/i, '重製修復版'],
    [/restored\s+version/i, '修復版'],
    [/導演剪輯版|導演剪接版|导演剪辑版|導演版|导演版/, '導演剪輯版'],
    [/周年紀念版|週年紀念版|周年纪念版/, '周年紀念版'],
    [/未刪減版|無刪減版|未删减版|无删减版/, '未刪減版'],
    [/加長版|加长版/, '加長版'],
    [/戲院版|公映版|戏院版/, '戲院版'],
    [/劇場版|剧场版/, '劇場版'],
    [/修復版|修复版/, '修復版'],
    [/重製版|重制版/, '重製版'],
    [/完整版/, '完整版'],
    [/終極版|终极版/, '終極版'],
    [/特別版|特别版/, '特別版'],
    [/珍藏版|收藏版/, '珍藏版'],
    [/紀念版|纪念版/, '紀念版'],
    [/國際版|国际版/, '國際版'],
    [/刪減版|删减版/, '刪減版'],
    [/足本版/, '足本版']
  ];
  function editionNorm(text) {
    return String(text || '').replace(/[._\-]+/g, ' ')
      .replace(/\s+/g, ' ');
  }
  /* Edition label in text, only when real title text precedes the
     phrase ("The Final Cut" / a bare "劇場版" is a title, not an
     edition of something). */
  function editionLabelIn(text) {
    var t = editionNorm(text), best = null;
    EDITION_PATTERNS.forEach(function (pair) {
      var m = pair[0].exec(t);
      if (!m) return;
      var before = t.slice(0, m.index)
        .replace(/\b(the|a|an)\b/gi, ' ')
        .replace(/[\[\]【】()（）{}]/g, ' ').trim();
      if (!before) return;
      if (!best || m.index < best.index)
        best = { index: m.index, label: pair[1] };
    });
    return best ? best.label : '';
  }
  function stripEditionTags(t) {
    var out = t;
    EDITION_PATTERNS.forEach(function (pair) {
      var re = new RegExp(pair[0].source, 'gi');
      out = out.replace(re, function (match, offset) {
        /* a leading phrase is title text, not a trailing edition;
           CJK tags may be glued to the title (某電影導演剪輯版) */
        return offset > 0 ? ' ' : match;
      });
    });
    /* never strip a title down to nothing / an article / a year
       ("The Final Cut 2004" is a film title, not an edition) */
    var rest = out.split(/\s+/).filter(function (w) {
      return w && !/^(the|a|an)$/i.test(w) && !/^\d+$/.test(w) &&
        !QUALITY_TAGS[w.toLowerCase()];
    }).join(' ');
    return rest ? out : t;
  }
  function cleanTitle(raw) {
    var t = String(raw || '');
    t = t.replace(/\[[^\]]*\]/g, ' ').replace(/【[^】]*】/g, ' ')
         .replace(/\([^)]*\)/g, ' ').replace(/（[^）]*）/g, ' ')
         .replace(/\{[^}]*\}/g, ' ');
    t = t.replace(/[._]+/g, ' ').replace(/\s+-\s+/g, ' ').replace(/-/g, ' ');
    t = stripEditionTags(t);
    var words = t.split(/\s+/).filter(Boolean), out = [];
    for (var i = 0; i < words.length; i++) {
      var w = words[i], lw = w.toLowerCase().replace(/[^a-z0-9.一-鿿]/g, '');
      if (QUALITY_TAGS[lw] || QUALITY_TAGS[lw.replace(/\./g, '')]) break;
      if (/^(19|20)\d{2}$/.test(w) && out.length) break;
      out.push(w);
    }
    return out.join(' ').replace(/\s+/g, ' ').trim();
  }
  /* Latin fold for matching (v1.9.9): fullwidth letters/digits
     (Ｒｕｎｎｉｎｇ, typed with a CJK IME or present in fansub
     titles) and accented Latin (Amélie, Café, Señorita) used to
     normalise to strings no halfwidth/unaccented search could
     ever match — probed 7 of 9 such searches returning nothing.
     Fold both sides to plain ASCII; CJK/Hangul pass through
     untouched (no NFD, which would decompose Hangul). */
  var LATIN_FOLD = (function () {
    var groups = { a: 'àáâãäåāăąǎȁȃạảấầẩẫậắằẳẵặ',
      c: 'çćĉċč', d: 'ďđð', e: 'èéêëēĕėęěȅȇẹẻẽếềểễệ',
      g: 'ĝğġģ', h: 'ĥħ', i: 'ìíîïĩīĭįıǐȉȋịỉ', j: 'ĵ', k: 'ķ',
      l: 'ĺļľŀł', n: 'ñńņň', o: 'òóôõöøōŏőǒȍȏọỏốồổỗộớờởỡợơ',
      r: 'ŕŗř', s: 'śŝşšș', t: 'ţťŧț',
      u: 'ùúûüũūŭůűųǔȕȗụủứừửữựư', y: 'ýÿŷỳỵỷỹ', z: 'źżž',
      ae: 'æ', oe: 'œ', ss: 'ß', th: 'þ' };
    var map = {};
    Object.keys(groups).forEach(function (plain) {
      groups[plain].split('').forEach(function (ch) {
        map[ch] = plain;
      });
    });
    return map;
  })();
  function normalizeTitle(title) {
    return String(title || '')
      .replace(/[\uFF01-\uFF5E]/g, function (ch) {
        return String.fromCharCode(ch.charCodeAt(0) - 0xFEE0);
      })
      .replace(/\u3000/g, ' ')
      .toLowerCase()
      .replace(/[\u00e0-\u017f\u0180-\u024f\u1e00-\u1eff]/g,
        function (ch) { return LATIN_FOLD[ch] || ch; })
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/[\s._\-'’":：·・,，!！?？&+()（）\[\]【】]/g, '');
  }
  function isYearText(t) {
    return /^(19|20)\d{2}年?$/.test(String(t || '').trim());
  }
  function isPureNumericTitle(t) {
    return /^\d+$/.test(normalizeTitle(t));
  }
  /* Weak titles must never drive TMDB matching: pure numbers ("2010",
     "10"), 1-char CJK, <3-char latin. A wrong poster is worse than a
     title tile. (1917-style numeric movie titles are handled by an
     explicit year+exact exception in pickTmdbMatchDiag.) */
  function isWeakTitle(t) {
    var n = normalizeTitle(t);
    if (!n || /^\d+$/.test(n)) return true;
    if (/[\u3400-\u9fff]/.test(n)) return n.length < 2;
    return n.length < 3;
  }
  function isYearSeason(sn) { return sn >= 1900 && sn <= 2099; }
  /* Variety shows grouped by year folder (Running Man/2010/E001) are
     ONE season with absolute episode numbers on TMDB (verified:
     Running Man = S1 E1..E800+, first aired 2010-07-11), so the
     display year-group maps to TMDB season 1 for episode metadata. */
  function tmdbSeasonFor(sn) {
    /* season 0 is TMDB's specials season (SP/OVA), never season 1 */
    return isYearSeason(sn) ? 1 : (sn == null ? 1 : sn);
  }
  /* Specials sort after regular seasons (tabs + next-episode), so the
     last regular episode flows into the special, not the reverse. */
  function seasonSortKey(sn) { return sn === 0 ? 9999 : (sn || 0); }
  function episodeMetaKey(sn, ep) { return tmdbSeasonFor(sn) + '_' + ep; }
  function seasonLabel(sn) {
    if (sn === 0) return '特別篇';
    return isYearSeason(sn) ? sn + ' 年' : '第 ' + sn + ' 季';
  }
  function seasonCountLabel(entry) {
    var list = (entry && entry.seasonList) || [];
    var regular = list.filter(function (sn) { return sn !== 0; });
    var eps = ((entry && entry.episodes) || []).length;
    if (!regular.length) return '特別篇・' + eps + ' 集';
    var unit = regular.every(isYearSeason) ? ' 年' : ' 季';
    return regular.length + unit + '・' + eps + ' 集' +
      (regular.length !== list.length ? '（含特別篇）' : '');
  }
  var GENERIC_FOLDERS = { '電影':1,'剧集':1,'劇集':1,'电视剧':1,'電視劇':1,'影視':1,
    '影片':1,'视频':1,'視頻':1,'movies':1,'movie':1,'tv':1,'shows':1,'series':1,
    'downloads':1,'download':1,'onedrive':1,'文件':1,'檔案':1,'media':1,'video':1,
    'videos':1,'綜藝':1,'综艺':1,'動畫':1,'动画':1,'anime':1,'收藏':1,
    'tv shows':1,'tv show':1,'television':1,'films':1,'film':1 };
  /* folders that say "series live here" (v1.7.4): a bare episode
     number inside one is trusted; a 電影 folder never is */
  var TV_FOLDERS = { '劇集':1,'剧集':1,'電視劇':1,'电视剧':1,'綜藝':1,'综艺':1,
    '動畫':1,'动画':1,'anime':1,'tv':1,'shows':1,'series':1,
    'tv shows':1,'tv show':1,'television':1 };
  function episodeRangeEnd(episode, endText) {
    if (!endText) return null;
    var e = parseInt(endText, 10);
    return e > episode && e - episode <= 20 ? e : null;
  }
  /* real calendar date (v1.8.8): 20240230 / 2024.13.45 are not
     air dates — they used to become episode 20240230 / a series
     labelled "2024-13-45" (probed) */
  function validDateParts(y, mo, dd) {
    if (!(y >= 1900 && y <= 2099 && mo >= 1 && mo <= 12 && dd >= 1))
      return false;
    var dim = [31, (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0
      ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][mo - 1];
    return dd <= dim;
  }
  function parentSegments(parentPath) {
    var path = String(parentPath || '');
    path = path.replace(/^\/drive\/root:?/i, '').replace(/^root:?/i, '');
    try { path = decodeURIComponent(path); } catch (e) {}
    return path.split('/').map(function (x) { return x.trim(); }).filter(Boolean);
  }
  var ROMAN_SEASON = { I: 1, II: 2, III: 3, IV: 4, V: 5, VI: 6,
    VII: 7, VIII: 8, IX: 9, X: 10,
    'Ⅰ': 1, 'Ⅱ': 2, 'Ⅲ': 3, 'Ⅳ': 4, 'Ⅴ': 5, 'Ⅵ': 6, 'Ⅶ': 7,
    'Ⅷ': 8, 'Ⅸ': 9, 'Ⅹ': 10 };
  function seasonFromText(text) {
    var t = String(text || '');
    /* ordinal/roman season (v1.10.26): "Show 2nd Season EP03" /
       "Show Season II EP01" / "Show Season Ⅲ EP01" used to parse
       as season 1 with the season words polluting the title
       (probed), splitting one show across season tabs and sending
       the polluted title to TMDB. */
    var m = /\b(\d{1,2})(?:st|nd|rd|th)[\s._-]*Season\b/i.exec(t) ||
            /\bSeason[\s._-]?(\d{1,2})\b/i.exec(t) ||
            /* Korean/Japanese season words (v1.10.32): 시즌2 /
               シーズン2 / 第2シーズン used to pin season 1 and
               pollute the title; a 시즌2 folder even became the
               show title (probed) */
            /(?:시즌|シーズン)[\s._-]?(\d{1,2})(?=$|[\s._\-\[【(（])/.exec(t) ||
            /第\s*(\d{1,2})\s*シーズン/.exec(t) ||
            /\bSeason[\s._-]?(VIII|VII|VI|IV|IX|III|II|X|V|Ⅰ|Ⅱ|Ⅲ|Ⅳ|Ⅴ|Ⅵ|Ⅶ|Ⅷ|Ⅸ|Ⅹ)(?=$|[\s._\-\[【(（])/i.exec(t) ||
            /第\s*([0-9]+|[零一二兩三四五六七八九十百廿卅]+)\s*季/.exec(t) ||
            /(?:^|[\s._\-\[])S(\d{1,2})(?=$|[\s._\-\]])/i.exec(t);
    if (!m) return null;
    var n = ROMAN_SEASON[String(m[1]).toUpperCase()] != null
      ? ROMAN_SEASON[String(m[1]).toUpperCase()] : cnNumber(m[1]);
    return n != null && n >= 0 && n <= 99 ? n : null;
  }
  /* strip a season phrase from a title/folder fragment (v1.10.26) */
  function stripSeasonPhrase(text) {
    return String(text || '')
      .replace(/\b\d{1,2}(?:st|nd|rd|th)[\s._-]*Season\b/gi, ' ')
      .replace(/\bSeason[\s._-]?(?:\d{1,2}|VIII|VII|VI|IV|IX|III|II|X|V|Ⅰ|Ⅱ|Ⅲ|Ⅳ|Ⅴ|Ⅵ|Ⅶ|Ⅷ|Ⅸ|Ⅹ)(?=$|[\s._\-\[【(（])/gi, ' ')
      .replace(/第\s*[0-9零一二兩三四五六七八九十百廿卅]+\s*季/g, ' ')
      .replace(/(?:시즌|シーズン)[\s._-]?\d{1,2}(?=$|[\s._\-\[【(（])/g, ' ')
      .replace(/第\s*\d{1,2}\s*シーズン/g, ' ');
  }
  /* Show-name signal from folder path:
     "劇集/男親女愛/第二季" -> 男親女愛, season 2
     "Running Man/2010" -> Running Man, yearSeason 2010
     A pure-year / pure-numeric / season folder is NEVER the show
     name; keep walking up to the real show folder. (v1.3.0 bug:
     "2010" became the title, then dedupe truncated it to "10".) */
  var CATEGORY_FOLDERS = { '綜藝': '綜藝', '综艺': '綜藝', '綜藝節目': '綜藝節目',
    '综艺节目': '綜藝節目', '韓綜': '韓國綜藝', '韩综': '韓國綜藝',
    '韓國綜藝': '韓國綜藝', '韩国综艺': '韓國綜藝',
    /* variety folders beyond Korean (v1.7.3): 港綜/台綜/日綜/陸綜…
       were not categories at all — the folder word became a fake
       show name (loose S01E01 files grouped as a series literally
       titled 台綜) and every non-Korean variety show shared one
       generic 綜藝節目 row. Simplified spellings map to the same row. */
    '港綜': '香港綜藝', '港综': '香港綜藝',
    '香港綜藝': '香港綜藝', '香港综艺': '香港綜藝',
    '台綜': '台灣綜藝', '台综': '台灣綜藝',
    '台灣綜藝': '台灣綜藝', '台湾综艺': '台灣綜藝',
    '陸綜': '內地綜藝', '陆综': '內地綜藝',
    '內地綜藝': '內地綜藝', '内地综艺': '內地綜藝',
    '中國綜藝': '內地綜藝', '中国综艺': '內地綜藝',
    '日綜': '日本綜藝', '日综': '日本綜藝',
    '日本綜藝': '日本綜藝', '日本综艺': '日本綜藝',
    '美綜': '美國綜藝', '美综': '美國綜藝',
    '美國綜藝': '美國綜藝', '美国综艺': '美國綜藝',
    '英綜': '英國綜藝', '英综': '英國綜藝',
    '英國綜藝': '英國綜藝', '英国综艺': '英國綜藝',
    /* variety folders beyond the first seven origins (v1.10.11):
       泰綜/泰國綜藝/法綜… were not categories — 泰國綜藝 became a
       fake show name and the titles got no row (probed), while
       泰劇/法劇 folders already worked. Ambiguous shorts （印綜/
       澳綜/西綜） deliberately omitted. Simplified map to same. */
    '泰綜': '泰國綜藝', '泰综': '泰國綜藝',
    '泰國綜藝': '泰國綜藝', '泰国综艺': '泰國綜藝',
    '印度綜藝': '印度綜藝', '印度综艺': '印度綜藝',
    '法綜': '法國綜藝', '法综': '法國綜藝',
    '法國綜藝': '法國綜藝', '法国综艺': '法國綜藝',
    '西班牙綜藝': '西班牙綜藝', '西班牙综艺': '西班牙綜藝',
    '德綜': '德國綜藝', '德综': '德國綜藝',
    '德國綜藝': '德國綜藝', '德国综艺': '德國綜藝',
    '意大利綜藝': '意大利綜藝', '意大利综艺': '意大利綜藝',
    '澳洲綜藝': '澳洲綜藝', '澳洲综艺': '澳洲綜藝',
    '加拿大綜藝': '加拿大綜藝', '加拿大综艺': '加拿大綜藝',
    '新加坡綜藝': '新加坡綜藝', '新加坡综艺': '新加坡綜藝',
    '馬綜': '馬來西亞綜藝', '马综': '馬來西亞綜藝',
    '馬來西亞綜藝': '馬來西亞綜藝', '马来西亚综艺': '馬來西亞綜藝',
    '菲律賓綜藝': '菲律賓綜藝', '菲律宾综艺': '菲律賓綜藝',
    '印尼綜藝': '印尼綜藝', '印尼综艺': '印尼綜藝',
    '越綜': '越南綜藝', '越综': '越南綜藝',
    '越南綜藝': '越南綜藝', '越南综艺': '越南綜藝',
    '荷綜': '荷蘭綜藝', '荷综': '荷蘭綜藝',
    '荷蘭綜藝': '荷蘭綜藝', '荷兰综艺': '荷蘭綜藝',
    '瑞典綜藝': '瑞典綜藝', '瑞典综艺': '瑞典綜藝',
    '丹麥綜藝': '丹麥綜藝', '丹麦综艺': '丹麥綜藝',
    '挪威綜藝': '挪威綜藝', '挪威综艺': '挪威綜藝',
    '芬蘭綜藝': '芬蘭綜藝', '芬兰综艺': '芬蘭綜藝',
    '土耳其綜藝': '土耳其綜藝', '土耳其综艺': '土耳其綜藝',
    '俄綜': '俄羅斯綜藝', '俄综': '俄羅斯綜藝',
    '俄羅斯綜藝': '俄羅斯綜藝', '俄罗斯综艺': '俄羅斯綜藝',
    '波蘭綜藝': '波蘭綜藝', '波兰综艺': '波蘭綜藝',
    '墨西哥綜藝': '墨西哥綜藝', '墨西哥综艺': '墨西哥綜藝',
    '巴西綜藝': '巴西綜藝', '巴西综艺': '巴西綜藝',
    '紐西蘭綜藝': '紐西蘭綜藝', '新西兰综艺': '紐西蘭綜藝',
    '新西蘭綜藝': '紐西蘭綜藝',
    '愛爾蘭綜藝': '愛爾蘭綜藝', '爱尔兰综艺': '愛爾蘭綜藝',
    '澳門綜藝': '澳門綜藝', '澳门综艺': '澳門綜藝',
    '港劇': '港劇', '港剧': '港劇', '港產片': '港產片', '港产片': '港產片',
    '香港電影': '港產片', '香港电影': '港產片',
    '韓劇': '韓劇', '韩剧': '韓劇', '韓國電影': '韓國電影',
    '韩国电影': '韓國電影', '日劇': '日劇', '日剧': '日劇',
    '日本電影': '日本電影', '日本电影': '日本電影',
    '美劇': '美劇', '美剧': '美劇', '美國電影': '美國電影',
    '美国电影': '美國電影', '英劇': '英劇', '英剧': '英劇',
    '台劇': '台劇', '台剧': '台劇', '台灣電影': '台灣電影',
    '台湾电影': '台灣電影', '陸劇': '陸劇', '陆剧': '陸劇',
    '內地劇': '陸劇', '内地剧': '陸劇', '內地電影': '內地電影',
    '内地电影': '內地電影',
    /* origin folders beyond the first seven (v1.6.8): without these
       泰劇/泰國電影/印度電影/法劇… were not categories at all — the
       folder word could become a fake show name and the title got
       no category row. Simplified spellings map to the same row. */
    '泰劇': '泰劇', '泰剧': '泰劇', '泰國電影': '泰國電影',
    '泰国电影': '泰國電影', '印度劇': '印度劇', '印度剧': '印度劇',
    '印度電影': '印度電影', '印度电影': '印度電影',
    '法劇': '法劇', '法剧': '法劇', '法國電影': '法國電影',
    '法国电影': '法國電影', '西班牙劇': '西班牙劇',
    '西班牙剧': '西班牙劇', '西班牙電影': '西班牙電影',
    '西班牙电影': '西班牙電影', '德劇': '德劇', '德剧': '德劇',
    '德國電影': '德國電影', '德国电影': '德國電影',
    '意大利劇': '意大利劇', '意大利剧': '意大利劇',
    '意大利電影': '意大利電影', '意大利电影': '意大利電影',
    '澳洲劇': '澳洲劇', '澳洲剧': '澳洲劇',
    '澳洲電影': '澳洲電影', '澳洲电影': '澳洲電影',
    '加拿大劇': '加拿大劇', '加拿大剧': '加拿大劇',
    '加拿大電影': '加拿大電影', '加拿大电影': '加拿大電影',
    '新加坡劇': '新加坡劇', '新加坡剧': '新加坡劇',
    '新加坡電影': '新加坡電影', '新加坡电影': '新加坡電影',
    '馬來西亞劇': '馬來西亞劇', '马来西亚剧': '馬來西亞劇',
    '馬來西亞電影': '馬來西亞電影', '马来西亚电影': '馬來西亞電影',
    '菲律賓劇': '菲律賓劇', '菲律宾剧': '菲律賓劇',
    '菲律賓電影': '菲律賓電影', '菲律宾电影': '菲律賓電影',
    '印尼劇': '印尼劇', '印尼剧': '印尼劇',
    '印尼電影': '印尼電影', '印尼电影': '印尼電影',
    '越南劇': '越南劇', '越南剧': '越南劇',
    '越南電影': '越南電影', '越南电影': '越南電影',
    /* more origin folders (v1.10.2): 荷蘭劇/瑞典電影/澳門電影…
       were not categories — the folder word could become a fake
       show name and the title got no category row (probed).
       Simplified spellings map to the same row. */
    '荷蘭劇': '荷蘭劇', '荷兰剧': '荷蘭劇',
    '荷蘭電影': '荷蘭電影', '荷兰电影': '荷蘭電影',
    '瑞典劇': '瑞典劇', '瑞典剧': '瑞典劇',
    '瑞典電影': '瑞典電影', '瑞典电影': '瑞典電影',
    '丹麥劇': '丹麥劇', '丹麦剧': '丹麥劇',
    '丹麥電影': '丹麥電影', '丹麦电影': '丹麥電影',
    '挪威劇': '挪威劇', '挪威剧': '挪威劇',
    '挪威電影': '挪威電影', '挪威电影': '挪威電影',
    '芬蘭劇': '芬蘭劇', '芬兰剧': '芬蘭劇',
    '芬蘭電影': '芬蘭電影', '芬兰电影': '芬蘭電影',
    '土耳其劇': '土耳其劇', '土耳其剧': '土耳其劇',
    '土耳其電影': '土耳其電影', '土耳其电影': '土耳其電影',
    '俄羅斯劇': '俄羅斯劇', '俄罗斯剧': '俄羅斯劇',
    '俄羅斯電影': '俄羅斯電影', '俄罗斯电影': '俄羅斯電影',
    '俄劇': '俄羅斯劇',
    '俄剧': '俄羅斯劇',
    '波蘭劇': '波蘭劇', '波兰剧': '波蘭劇',
    '波蘭電影': '波蘭電影', '波兰电影': '波蘭電影',
    '墨西哥劇': '墨西哥劇', '墨西哥剧': '墨西哥劇',
    '墨西哥電影': '墨西哥電影', '墨西哥电影': '墨西哥電影',
    '巴西劇': '巴西劇', '巴西剧': '巴西劇',
    '巴西電影': '巴西電影', '巴西电影': '巴西電影',
    '紐西蘭劇': '紐西蘭劇', '新西兰剧': '紐西蘭劇',
    '紐西蘭電影': '紐西蘭電影', '新西兰电影': '紐西蘭電影',
    '新西蘭劇': '紐西蘭劇',
    '新西蘭電影': '紐西蘭電影',
    '愛爾蘭劇': '愛爾蘭劇', '爱尔兰剧': '愛爾蘭劇',
    '愛爾蘭電影': '愛爾蘭電影', '爱尔兰电影': '愛爾蘭電影',
    '澳門劇': '澳門劇', '澳门剧': '澳門劇',
    '澳門電影': '澳門電影', '澳门电影': '澳門電影',
    /* long-form origin folders (v1.10.16): short forms （港劇/韓劇/
       英劇） and most long forms （印度劇/澳門劇） were categories, but
       香港劇/韓國劇/日本劇/美國劇/英國劇/英國電影/台灣劇/中國劇/
       中國電影/泰國劇/法國劇/德國劇 were not — probed, a loose
       S01E01 inside one grouped as a series literally titled the
       folder, with no category row. Simplified spellings map to the
       same row; the hint stays type-aware in classifyEntry, so a
       film in a 劇 folder still lands on the film row. Ambiguous
       國產片/華語電影 deliberately stay unassigned. */
    '香港劇': '港劇', '香港剧': '港劇',
    '韓國劇': '韓劇', '韩国剧': '韓劇',
    '日本劇': '日劇', '日本剧': '日劇',
    '美國劇': '美劇', '美国剧': '美劇',
    '英國劇': '英劇', '英国剧': '英劇',
    '英國電影': '英國電影', '英国电影': '英國電影',
    '台灣劇': '台劇', '台湾剧': '台劇',
    '中國劇': '陸劇', '中国剧': '陸劇',
    '中國電影': '內地電影', '中国电影': '內地電影',
    '泰國劇': '泰劇', '泰国剧': '泰劇',
    '法國劇': '法劇', '法国剧': '法劇',
    '德國劇': '德劇', '德国剧': '德劇',
    '紀錄片': '紀錄片', '纪录片': '紀錄片',
    '動畫': '動畫', '动画': '動畫', '喜劇': '喜劇', '喜剧': '喜劇',
    '喜劇片': '喜劇', '喜剧片': '喜劇',
    '動作': '動作', '动作': '動作', '動作片': '動作', '动作片': '動作',
    /* genre folders (v1.6.4): without these a 恐怖/懸疑/… folder was
       not a category at all and became the show name, grouping loose
       S01E01 files into a fake series literally titled 恐怖 */
    '恐怖': '恐怖', '恐怖片': '恐怖', '懸疑': '懸疑', '悬疑': '懸疑',
    '驚悚': '懸疑', '惊悚': '懸疑', '懸疑驚悚': '懸疑',
    '愛情': '愛情', '爱情': '愛情', '愛情片': '愛情', '爱情片': '愛情',
    '科幻': '科幻', '科幻片': '科幻', '犯罪': '犯罪',
    '奇幻': '奇幻', '冒險': '冒險', '冒险': '冒險',
    '家庭': '家庭', '兒童': '兒童', '儿童': '兒童',
    '兒童片': '兒童', '儿童片': '兒童',
    '戰爭': '戰爭', '战争': '戰爭', '歷史': '歷史', '历史': '歷史',
    '劇情': '劇情', '剧情': '劇情',
    /* last genre folders (v1.7.8): 音樂/演唱會/西部/新聞/電視電影
       were not categories — the folder word became a fake show
       name and the titles got no category row (probed). */
    '音樂': '音樂', '音乐': '音樂', '音樂會': '音樂', '音乐会': '音樂',
    '演唱會': '音樂', '演唱会': '音樂', '音樂劇': '音樂',
    '音乐剧': '音樂', '音樂片': '音樂', '音乐片': '音樂',
    '西部': '西部', '西部片': '西部',
    '新聞': '新聞', '新闻': '新聞',
    '電視電影': '電視電影', '电视电影': '電視電影',
    /* name-only genre folders (v1.8.7): 體育/美食/旅遊/… were not
       categories — the folder word became a fake show name and the
       titles got no row (probed, same as 音樂/西部 in v1.7.8).
       真人秀/脫口秀 folders are variety, 兒童節目 is 兒童, 動漫 is
       動畫, 肥皂劇 is 劇情. Simplified spellings map to same row. */
    '體育': '體育', '体育': '體育', '運動': '體育', '运动': '體育',
    '體育節目': '體育', '体育节目': '體育',
    '運動節目': '體育', '运动节目': '體育',
    '美食': '美食', '美食節目': '美食', '美食节目': '美食',
    '烹飪': '美食', '烹饪': '美食',
    '旅遊': '旅遊', '旅游': '旅遊', '旅行': '旅遊',
    '旅遊節目': '旅遊', '旅游节目': '旅遊',
    '自然': '自然', '超自然': '超自然',
    '醫療': '醫療', '医疗': '醫療',
    '醫療劇': '醫療', '医疗剧': '醫療',
    '法律': '法律', '律政': '法律', '律政劇': '法律',
    '間諜': '間諜', '间谍': '間諜',
    '家居': '家居', '裝修': '家居', '装修': '家居', 'DIY': '家居',
    '真人秀': '綜藝節目', '脫口秀': '綜藝節目', '脱口秀': '綜藝節目',
    '兒童節目': '兒童', '儿童节目': '兒童',
    '動漫': '動畫', '动漫': '動畫',
    '肥皂劇': '劇情', '肥皂剧': '劇情',
    /* cartoon / genre-film / Cantonese variety folders (v1.10.16):
       卡通/動畫片/動畫電影 and 劇情片/犯罪片/奇幻片/冒險片/戰爭片/
       歷史片/家庭片 were not categories (probed: fake show name, no
       row) while 喜劇片/動作片/恐怖片/愛情片/科幻片 already were.
       真人騷/脫口騷 are the Cantonese spellings of the variety
       folders that already worked in Mandarin spelling. */
    '卡通': '動畫', '卡通片': '動畫',
    '動畫片': '動畫', '动画片': '動畫',
    '動畫電影': '動畫', '动画电影': '動畫',
    '劇情片': '劇情', '剧情片': '劇情', '犯罪片': '犯罪',
    '奇幻片': '奇幻', '冒險片': '冒險', '冒险片': '冒險',
    '戰爭片': '戰爭', '战争片': '戰爭',
    '歷史片': '歷史', '历史片': '歷史', '家庭片': '家庭',
    '真人騷': '綜藝節目', '脫口騷': '綜藝節目',
    /* English category folders (v1.10.25): every Chinese spelling
       was a category but English ones were not — probed, a show in
       TV Shows/K-Drama/Comedy/Documentaries grouped under the
       folder word as a fake title with no category row, and Anime/
       Movies got no row. Lowercase keys, looked up case-insensitively
       (categoryFolder below); hints stay type-aware in
       classifyEntry, so a film in K-Drama lands on 韓國電影.
       Ambiguous wrappers (Netflix/Disney/Chinese Drama) stay
       unassigned, exactly like 國產片. */
    'anime': '動畫', 'animation': '動畫', 'cartoons': '動畫',
    'cartoon': '動畫',
    'documentary': '紀錄片', 'documentaries': '紀錄片',
    'variety': '綜藝節目', 'variety shows': '綜藝節目',
    'reality': '綜藝節目', 'reality shows': '綜藝節目',
    'talk shows': '綜藝節目',
    'korean variety': '韓國綜藝', 'japanese variety': '日本綜藝',
    'hong kong variety': '香港綜藝', 'taiwanese variety': '台灣綜藝',
    'k-drama': '韓劇', 'kdrama': '韓劇', 'korean drama': '韓劇',
    'korean dramas': '韓劇', 'korean movies': '韓國電影',
    'korean movie': '韓國電影',
    'j-drama': '日劇', 'japanese drama': '日劇',
    'japanese movies': '日本電影',
    'hk drama': '港劇', 'hong kong drama': '港劇',
    'hk movies': '港產片', 'hong kong movies': '港產片',
    'taiwanese drama': '台劇', 'taiwan drama': '台劇',
    'taiwanese movies': '台灣電影',
    'mainland drama': '陸劇', 'mainland movies': '內地電影',
    'thai drama': '泰劇', 'thai movies': '泰國電影',
    'indian drama': '印度劇', 'indian movies': '印度電影',
    'bollywood': '印度電影',
    'american drama': '美劇', 'us drama': '美劇',
    'american movies': '美國電影',
    'british drama': '英劇', 'british movies': '英國電影',
    'comedy': '喜劇', 'comedies': '喜劇', 'action': '動作',
    'horror': '恐怖', 'thriller': '懸疑', 'thrillers': '懸疑',
    'mystery': '懸疑', 'romance': '愛情', 'sci-fi': '科幻',
    'science fiction': '科幻', 'crime': '犯罪', 'fantasy': '奇幻',
    'adventure': '冒險', 'family': '家庭', 'kids': '兒童',
    'children': '兒童', 'war': '戰爭', 'history': '歷史',
    'historical': '歷史', 'drama': '劇情', 'dramas': '劇情',
    'music': '音樂', 'musicals': '音樂', 'concerts': '音樂',
    'western': '西部', 'westerns': '西部', 'news': '新聞',
    'sports': '體育', 'sport': '體育', 'food': '美食',
    'cooking': '美食', 'travel': '旅遊', 'nature': '自然',
    'wildlife': '自然', 'supernatural': '超自然',
    'medical': '醫療', 'legal': '法律', 'spy': '間諜',
    'espionage': '間諜', 'diy': '家居',
    'home improvement': '家居',
    'movies': '電影', 'movie': '電影', 'films': '電影',
    'film': '電影',
    '電影': '電影', '电影': '電影' };
  /* Decorated category folders (v1.10.31): 韓劇 (2024) / 【韓劇】 /
     01 韓劇 / 韓劇 HD / 韓劇-完結 / K-Drama (2024) / Movies 4K were
     not categories at all — probed, every title inside got no
     category row, and 01 韓劇 / 韓劇 HD / 紀錄片 HD even became a
     fake show title. Strip only known decoration (bracket wrapper
     or bracketed suffix, leading index/year, trailing year /
     quality / 完結 status) and look the remainder up exactly, so a
     show folder merely containing a category word （韓劇的世界）
     is never swallowed. Same stripping for the generic/TV folder
     checks, so 劇集 2024 still gives series context. */
  function stripFolderDecoration(seg) {
    var s = String(seg || '').trim(), prev = '';
    for (var i = 0; i < 5 && s && s !== prev; i++) {
      prev = s;
      /* 【韓劇】 is a wrapper around the category itself, while
         韓劇（完） is a bracketed suffix after it — strip the
         wrapper pair when the segment starts with a bracket,
         otherwise the trailing bracketed group */
      if (/^[【\[\(（]/.test(s))
        s = s.replace(/^[【\[\(（]\s*/, '').replace(/\s*[】\]\)）]$/, '');
      else
        s = s.replace(/\s*[【\[\(（][^】\]\)）]*[】\]\)）]\s*$/, '');
      s = s
        .replace(/^(?:19|20)\d{2}[\s\-_.]+(?=\S)/, '')
        .replace(/^\d{1,3}\s*[.\-、_]\s*(?=\S)/, '')
        .replace(/^\d{1,3}\s+(?=\S)/, '')
        .replace(/[\s\-_.]+(?:19|20)\d{2}$/, '')
        .replace(/[\s\-_.]+(?:4k|uhd|hd|2160p|1080p|720p)$/i, '')
        .replace(/[\s\-_.]*(?:已完結|完結|連載中|更新中)$/, '')
        .replace(/^[\s\-_.·]+|[\s\-_.·]+$/, '').trim();
    }
    return s;
  }
  function categoryFolder(seg) {
    return CATEGORY_FOLDERS[seg] ||
      CATEGORY_FOLDERS[String(seg || '').toLowerCase()] ||
      CATEGORY_FOLDERS[stripFolderDecoration(seg)] ||
      CATEGORY_FOLDERS[stripFolderDecoration(seg).toLowerCase()];
  }
  function folderSignal(parentPath) {
    var segs = parentSegments(parentPath), season = null,
        yearSeason = null, show = '', category = '';
    segs.forEach(function (seg) {
      var c = categoryFolder(seg);
      if (!c) return;
      /* outermost specific category wins (港劇/家庭 stays 港劇), but a
         generic wrapper must not swallow the specific folder inside
         it: 電影/恐怖 is 恐怖, 綜藝/韓綜 is 韓國綜藝 (v1.6.4).
         綜藝節目 is just as generic (v1.10.37, classification):
         probed, 綜藝節目/韓綜/Running Man (also 真人秀/韓綜 and
         Variety/Korean Variety) kept the generic 綜藝節目 hint, so
         the show landed on the generic row instead of 韓國綜藝
         until meta arrived. A specific inner folder now replaces
         any generic wrapper; generic-to-generic keeps the old
         result （電影/綜藝節目 stays 綜藝節目, 綜藝節目/綜藝 stays
         綜藝節目) and a generic inner folder never demotes a
         specific outer one （韓綜/綜藝節目 stays 韓國綜藝). */
      if (!category ||
          ((category === '電影' || category === '綜藝' ||
            category === '綜藝節目') &&
           c !== '電影' && c !== '綜藝' && c !== category))
        category = c;
    });
    for (var i = segs.length - 1; i >= 0; i--) {
      if (isYearText(segs[i])) {
        if (yearSeason == null) yearSeason = parseInt(segs[i], 10);
        continue;
      }
      var sn = seasonFromText(segs[i]);
      var cleaned = cleanTitle(stripSeasonPhrase(segs[i]));
      if (sn != null && season == null) season = sn;
      if (!show && cleaned && !GENERIC_FOLDERS[cleaned.toLowerCase()] &&
          !GENERIC_FOLDERS[stripFolderDecoration(segs[i]).toLowerCase()] &&
          !categoryFolder(segs[i]) && !categoryFolder(cleaned) &&
          !isPureNumericTitle(cleaned) &&
          normalizeTitle(cleaned).length >= 2 &&
          !/^(season|s)\s*\d+$/i.test(cleaned)) {
        /* a pure season folder ("Season 2"/"第二季") cleans to empty/generic */
        if (!(sn != null && cleaned.length < 3)) show = cleaned;
      }
      if (show && (season != null || yearSeason != null)) break;
    }
    return { show: show, season: season, yearSeason: yearSeason,
             category: category, segments: segs };
  }
  /* Parse a filename (+ optional parent folder path) into
     {title, year, season, episode, episodeLabel, type, confidence}.
     Efficiency (v1.10.35): this pure name+path parse is the hot
     core of groupLibrary (~3/4 of a 2000-file regroup probed on
     desktop), and regrouping reruns over the same files whenever
     another account finishes syncing, a delta lands, or the
     continue row re-parses on home renders. Memoised by exact
     name+path, bounded clear-all at the cap (evicted files simply
     re-parse); every hit returns a shallow copy — all fields are
     primitives — so a caller mutating its result (rec.parsed)
     can never poison later parses of the same file. */
  var PARSE_FILENAME_CACHE_MAX = 4096;
  var parseFilenameCache =
    (typeof Map !== 'undefined') ? new Map() : null;
  function parseFilenameCacheSize() {
    return parseFilenameCache ? parseFilenameCache.size : 0;
  }
  function clearParseFilenameCache() {
    if (parseFilenameCache) parseFilenameCache.clear();
  }
  function parseFilename(name, parentPath) {
    if (!parseFilenameCache)
      return parseFilenameUncached(name, parentPath);
    var key = String(name || '') + '\n' + String(parentPath || '');
    var hit = parseFilenameCache.get(key);
    if (!hit) {
      hit = parseFilenameUncached(name, parentPath);
      if (parseFilenameCache.size >= PARSE_FILENAME_CACHE_MAX)
        parseFilenameCache.clear();
      parseFilenameCache.set(key, hit);
    }
    var copy = {};
    Object.keys(hit).forEach(function (k) { copy[k] = hit[k]; });
    return copy;
  }
  function parseFilenameUncached(name, parentPath) {
    var base = foldFullWidth(baseName(name || ''));
    var folder = folderSignal(foldFullWidth(parentPath || ''));
    /* series context (v1.7.4): show folder, a drama/variety/anime
       category folder （港劇/台灣綜藝/動畫…), or a generic TV folder.
       A movie category （電影/港產片） is deliberately not context. */
    var seriesFolder = !!(folder.show ||
      /劇$|綜藝|動畫/.test(folder.category || '') ||
      (folder.segments || []).some(function (s) {
        return TV_FOLDERS[s.toLowerCase()] ||
          TV_FOLDERS[stripFolderDecoration(s).toLowerCase()]; }));
    var season = null, episode = null, episodeEnd = null, label = '',
        titlePart = base, rest = '', episodePart = 0;
    var airDate = '';
    var confidence = 'low';
    /* a trailing v2/v3 is a revised re-release of the SAME episode
       (S01E01v2, E01v2, [01v2] — v1.6.9); without allowing it the
       whole file fell out of series parsing into 其他影片 */
    /* a glued A-D suffix (EP01A / S01E01B, v1.10.22) is a split
       part, read from `rest` below; the marker regexes only need
       to stop before it instead of rejecting the whole file */
    var m = /\bS(\d{1,2})[\s._-]?(?:EP|E)[\s._-]?(\d{1,4})(?:[\s._\-+~&]?(?:EP|E)[\s._-]?(\d{1,4})|[-~+&](\d{1,3})(?![0-9pP]))?(?:v\d{1,2})?(?:(?=[A-Da-d](?=$|[\s._\-\[【(（\]】)）]))|\b)/i.exec(base) ||
            /\bSeason[\s._-]?(\d{1,2})[\s._-]?(?:Episode|EP|E)[\s._-]?(\d{1,4})(?:v\d{1,2})?(?:(?=[A-Da-d](?=$|[\s._\-\[【(（\]】)）]))|\b)/i.exec(base) ||
            /\b(\d{1,2})x(\d{1,3})(?:v\d{1,2})?(?:(?=[A-Da-d](?=$|[\s._\-\[【(（\]】)）]))|\b)/.exec(base);
    if (m) {
      season = parseInt(m[1], 10); episode = parseInt(m[2], 10);
      /* double-episode file S01E01E02 / S01E01-E02 / S01E01~E02 /
         S01E01&E02 / S01E01-02 (v1.9.6: ~ and & used to drop the
         range end, so auto-next looked for the covered E02 and
         stopped instead of continuing to E03): one
         file covering a range; a bogus end (quality/year) is ignored */
      var rangeEnd = m[3] || m[4];
      if (rangeEnd) {
        var re2 = parseInt(rangeEnd, 10);
        if (re2 > episode && re2 - episode <= 10) {
          episodeEnd = re2; label = '第' + episode + '-' + re2 + '集';
        }
      }
      titlePart = base.slice(0, m.index); rest = base.slice(m.index + m[0].length);
      confidence = 'high';
    } else if ((m = /(^|[\s._\-\[【(（]|[一-鿿])第?\s*((?:19|20)\d{2})(\d{2})(\d{2})\s*期/.exec(base)) &&
               validDateParts(parseInt(m[2], 10), parseInt(m[3], 10),
                 parseInt(m[4], 10)) &&
               (folder.show || cleanTitle(base.slice(0, m.index) +
                 (/[一-鿿]/.test(m[1]) ? m[1] : '')))) {
      /* date-as-issue-number variety episode (v1.8.8): 某綜藝
         第20240107期 used to parse as episode 20240107 of season 1
         (label 第20240107集）, and 某綜藝 20240107期 fell out as a
         separate movie card titled with the date (probed). Same
         air-date structure as 2024.01.07. */
      episode = parseInt(m[2], 10) * 10000 + parseInt(m[3], 10) * 100 +
        parseInt(m[4], 10);
      label = m[2] + '-' + m[3] + '-' + m[4];
      airDate = label;
      season = folder.yearSeason || parseInt(m[2], 10);
      titlePart = base.slice(0, m.index) +
        (/[一-鿿]/.test(m[1]) ? m[1] : '');
      rest = base.slice(m.index + m[0].length);
      confidence = 'high';
    } else if ((m = /第\s*([0-9]+|[零一二兩三四五六七八九十百廿卅]+)\s*[期部][\s._-]*(?:第\s*)?(?:EP|E)?[\s._-]?(\d{1,3})\s*[集話话回]?(?=$|[\s._\-\[【(（「『上中下前後完])/.exec(base)) &&
               cnNumber(m[1]) != null && cnNumber(m[1]) >= 1 &&
               cnNumber(m[1]) <= 20 && parseInt(m[2], 10) >= 1 &&
               cleanTitle(base.slice(0, m.index))) {
      /* anime cour / part season (v1.10.26): 某動畫 第二期 01 /
         第2期 EP01 / 某劇 第2部 EP01 / 第二期 第01話 used to parse
         the cour number as the episode (episode 2, real episode
         dropped) or pollute the title (probed). A following
         episode number is required, so a variety issue alone
         （第730期 / 第2期） stays an episode and a movie part alone
         （某電影 第2部） stays a movie. */
      season = cnNumber(m[1]); episode = parseInt(m[2], 10);
      titlePart = base.slice(0, m.index);
      rest = base.slice(m.index + m[0].length);
      confidence = 'high';
    } else if ((m = /第\s*([0-9]+|[零一二兩三四五六七八九十百廿卅]+)\s*(?:[集話话回期夜幕]\s*)?[-~+至]\s*(?:第\s*)?([0-9]+|[零一二兩三四五六七八九十百廿卅]+)\s*[集話话回期夜幕]/.exec(base))) {
      /* 第01-02集 / 第1集-第2集 double-episode file */
      episode = cnNumber(m[1]);
      var cnEnd = cnNumber(m[2]);
      if (cnEnd != null && episode != null && cnEnd > episode &&
          cnEnd - episode <= 20) {
        episodeEnd = cnEnd; label = '第' + episode + '-' + cnEnd + '集';
      }
      season = seasonFromText(base) || folder.yearSeason || folder.season || 1;
      titlePart = base.slice(0, m.index)
        .replace(/第\s*[0-9零一二兩三四五六七八九十百廿卅]+\s*季/g, ' ');
      rest = base.slice(m.index + m[0].length);
      confidence = 'high';
    } else if ((m = /第\s*([0-9]+|[零一二兩三四五六七八九十百廿卅]+)\s*([集話话回期夜幕])/.exec(base))) {
      episode = cnNumber(m[1]);
      season = seasonFromText(base) || folder.yearSeason || folder.season || 1;
      titlePart = base.slice(0, m.index)
        .replace(/第\s*[0-9零一二兩三四五六七八九十百廿卅]+\s*季/g, ' ');
      rest = base.slice(m.index + m[0].length);
      confidence = 'high';
    } else if ((m = /(?:^|[\s._\-\[【(（])제\s*(\d{1,4})\s*[회화](?=$|[\s._\-】\]）【（「『])/.exec(base)) &&
               parseInt(m[1], 10) >= 1 &&
               (folder.show || cleanTitle(base.slice(0, m.index)))) {
      /* Korean 제N회/제N화 (v1.10.32): the standard Korean episode
         marker used to fall out as a separate movie card with the
         marker inside the title (probed), like 730회/01화 below */
      episode = parseInt(m[1], 10);
      season = seasonFromText(base) || folder.yearSeason || folder.season || 1;
      titlePart = base.slice(0, m.index);
      rest = base.slice(m.index + m[0].length);
      confidence = 'high';
    } else if ((m = /(?:^|[\s._\-\[【(（季])(\d{1,3})\s*(?:[-~+至]\s*(\d{1,3})\s*)?([集話话回期夜幕화]|회차?)(?=$|[\s._\-】\])）【（「『上中下前後]|[A-Da-d](?=$|[\s._\-\[【(（\]】)）]))/.exec(base)) &&
               parseInt(m[1], 10) >= 1 &&
               (folder.show || cleanTitle(base.slice(0, m.index)
                 .replace(/第\s*[0-9零一二兩三四五六七八九十百廿卅]+\s*季?/g, ' ')))) {
      /* bare episode suffix without 第: 男親女愛 01集 / 某劇 05-06集 /
         01話 / 第2季05集 — common HK naming that used to fall into
         電影/其他影片 as separate cards with no next-episode.
         A separator before the number is required, so 全20集 (total
         count glued to 全) and 第01集 (handled above) never match. */
      episode = parseInt(m[1], 10);
      if (m[2]) {
        var bareEnd = parseInt(m[2], 10);
        if (bareEnd > episode && bareEnd - episode <= 20) {
          episodeEnd = bareEnd; label = '第' + episode + '-' + bareEnd + '集';
        }
      }
      season = seasonFromText(base) || folder.yearSeason || folder.season || 1;
      titlePart = base.slice(0, m.index)
        .replace(/第\s*[0-9零一二兩三四五六七八九十百廿卅]+\s*季?/g, ' ');
      rest = base.slice(m.index + m[0].length);
      confidence = 'high';
    } else if ((m = /(?:^|[\s._\-\[【(（])(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日/.exec(base)) &&
               parseInt(m[1], 10) >= 1900 && parseInt(m[1], 10) <= 2099 &&
               parseInt(m[2], 10) >= 1 && parseInt(m[2], 10) <= 12 &&
               parseInt(m[3], 10) >= 1 && parseInt(m[3], 10) <= 31 &&
               (folder.show || cleanTitle(base.slice(0, m.index)))) {
      /* Chinese air-date episode: 某綜藝 2024年1月15日 (same structure
         as 2024.01.15; a bare date with no show signal stays a movie) */
      episode = parseInt(m[1], 10) * 10000 + parseInt(m[2], 10) * 100 +
        parseInt(m[3], 10);
      label = m[1] + '-' + (m[2].length < 2 ? '0' : '') + m[2] + '-' +
              (m[3].length < 2 ? '0' : '') + m[3];
      airDate = label;
      season = folder.yearSeason || parseInt(m[1], 10);
      titlePart = base.slice(0, m.index); rest = base.slice(m.index + m[0].length);
      confidence = 'high';
    } else if ((m = /(?:^|[\s._\-])Episode[\s._-]?(\d{1,4})(?:\s*[-~+]\s*(?:Episode[\s._-]?)?(\d{1,4}))?(?:v\d{1,2})?(?=$|[\s._\-\]】)）【（「『上中下前後]|[A-Da-d](?=$|[\s._\-\[【(（\]】)）]))/i.exec(base)) &&
               parseInt(m[1], 10) >= 1 &&
               (m[1].length >= 2 || seriesFolder) &&
               (folder.show || cleanTitle(base.slice(0, m.index)))) {
      /* spelled-out episode (v1.8.3): "Show Episode 01" /
         "Show - Episode 01" / "Show Episode 01-02" used to fall
         into 其他影片 as separate cards (the 01-02 form even kept
         "Episode" inside the title via the bare-range rule).
         Zero-padded / 2+ digit numbers only when loose, so a film
         title like "Star Wars Episode 1" stays a movie; inside a
         show/series folder a single digit is trusted. */
      episode = parseInt(m[1], 10);
      episodeEnd = episodeRangeEnd(episode, m[2]);
      if (episodeEnd) label = '第' + episode + '-' + episodeEnd + '集';
      season = seasonFromText(base) || folder.yearSeason || folder.season || 1;
      titlePart = base.slice(0, m.index); rest = base.slice(m.index + m[0].length);
      confidence = 'high';
    } else if ((m = /(?:^|[\s._\-\[【(（])EP[\s._-]?(\d{1,4})(?:[\s._\-+~&]?(?:EP|E)[\s._-]?(\d{1,4})|[-~+&](\d{1,3})(?![0-9pP]))?(?:v\d{1,2})?(?=$|[\s._\-\]】)）【（「『上中下前後]|完結篇|完結|大結局|最終回|最終話|完(?=$|[\s._\-\[【(（\]】)）])|[A-Da-d](?=$|[\s._\-\[【(（\]】)）]))/i.exec(base)) ||
               (m = /(?:^|[\s._\-\[【(（])E(\d{1,4})(?:[\s._\-+~&]?E(\d{1,4})|[-~+&](\d{1,3})(?![0-9pP]))?(?:v\d{1,2})?(?=$|[\s._\-\]】)）【（「『上中下前後]|完結篇|完結|大結局|最終回|最終話|完(?=$|[\s._\-\[【(（\]】)）])|[A-Da-d](?=$|[\s._\-\[【(（\]】)）]))/i.exec(base))) {
      /* glued finale marker (v1.10.26): EP12完結 / E12大結局 /
         EP12完 / E12最終回 used to fall out as low-confidence
         movie cards, splitting the finale from its series
         (probed); 第12集完 already worked via rest. */
      episode = parseInt(m[1], 10);
      var epRangeEnd = m[2] || m[3];
      if (epRangeEnd) {
        var ere = parseInt(epRangeEnd, 10);
        if (ere > episode && ere - episode <= 10) {
          episodeEnd = ere; label = '第' + episode + '-' + ere + '集';
        }
      }
      season = seasonFromText(base) || folder.yearSeason || folder.season || 1;
      titlePart = base.slice(0, m.index); rest = base.slice(m.index + m[0].length);
      confidence = 'high';
    } else if ((m = /\b((?:19|20)\d{2})[.\-_](\d{1,2})[.\-_](\d{1,2})\b/.exec(base)) &&
               m.index > 0 &&
               validDateParts(parseInt(m[1], 10), parseInt(m[2], 10),
                 parseInt(m[3], 10))) {
      /* date-based episode, e.g. 綜藝節目.2024.01.15 */
      episode = parseInt(m[1], 10) * 10000 + parseInt(m[2], 10) * 100 + parseInt(m[3], 10);
      label = m[1] + '-' + (m[2].length < 2 ? '0' : '') + m[2] + '-' +
              (m[3].length < 2 ? '0' : '') + m[3];
      airDate = label;
      season = folder.yearSeason || parseInt(m[1], 10);
      titlePart = base.slice(0, m.index); rest = base.slice(m.index + m[0].length);
      confidence = 'high';
    } else if ((m = /(^|[\s._\-\[【(（]|[一-鿿])((?:19|20)\d{2})(\d{2})(\d{2})(?=$|[\s._\-\]】)）]|[一-鿿])/.exec(base)) &&
               validDateParts(parseInt(m[2], 10), parseInt(m[3], 10),
                 parseInt(m[4], 10)) &&
               (folder.show || cleanTitle(base.slice(0, m.index) +
                 (/[一-鿿]/.test(m[1]) ? m[1] : ''))) &&
               (folder.show || seriesFolder ||
                /中字|字幕|繁中|简中|簡中|chs|cht|480p|720p|1080p|2160p|web[\s._\-]?dl|webrip|bluray|hdtv|hevc|x26[45]|h[\s._]?26[45]/i
                  .test(base.slice(m.index + m[0].length)))) {
      /* compact-date episode (v1.8.8): "20100711.mp4" /
         "Running Man 20100711.mp4" inside a show folder (Running Man
         pack style — without this these merged into ONE movie entry
         and TMDB movie-matched The Running Man / 逃亡遊戲）, and the
         same naming in a category folder （韓國綜藝/Running Man
         20240107 中字） or loose with a subtitle/quality marker
         after the date, which used to fall out as one movie card
         per date with the date inside the title (probed). A loose
         dated file with no marker （生日派對 20240107) stays a
         movie/other, and an impossible date (20240230) never
         becomes an episode. */
      episode = parseInt(m[2], 10) * 10000 + parseInt(m[3], 10) * 100 +
        parseInt(m[4], 10);
      label = m[2] + '-' + m[3] + '-' + m[4];
      airDate = label;
      season = folder.yearSeason || parseInt(m[2], 10);
      titlePart = base.slice(0, m.index) +
        (/[一-鿿]/.test(m[1]) ? m[1] : '');
      rest = base.slice(m.index + m[0].length);
      confidence = 'high';
    } else if (folder.show &&
               (folder.yearSeason || folder.season || folder.category) &&
               (m = /^\s*((?:19|20)\d{2})[.\-_](\d{1,2})[.\-_](\d{1,2})\b/.exec(base))) {
      /* "2010.07.11.mp4" inside Running Man/2010 */
      episode = parseInt(m[1], 10) * 10000 + parseInt(m[2], 10) * 100 +
        parseInt(m[3], 10);
      label = m[1] + '-' + (m[2].length < 2 ? '0' : '') + m[2] + '-' +
              (m[3].length < 2 ? '0' : '') + m[3];
      airDate = label;
      season = folder.yearSeason || parseInt(m[1], 10);
      titlePart = ''; rest = base.slice(m[0].length);
      confidence = 'high';
    } else if (folder.show && folder.yearSeason &&
               (m = /^\s*(\d{2})(\d{2})(\d{2})\s*$/.exec(base)) &&
               parseInt(m[2], 10) >= 1 && parseInt(m[2], 10) <= 12 &&
               parseInt(m[3], 10) >= 1 && parseInt(m[3], 10) <= 31) {
      /* "100711.mp4" (YYMMDD) inside Running Man/2010 */
      var yy2 = parseInt(m[1], 10);
      var fy2 = folder.yearSeason % 100 === yy2 ? folder.yearSeason
        : (yy2 <= 49 ? 2000 + yy2 : 1900 + yy2);
      episode = fy2 * 10000 + parseInt(m[2], 10) * 100 + parseInt(m[3], 10);
      label = fy2 + '-' + m[2] + '-' + m[3];
      airDate = label;
      season = folder.yearSeason;
      titlePart = ''; confidence = 'high';
    } else if ((folder.show || seriesFolder) &&
               (m = /(^|[\s._\-\[【(（]|[一-鿿])(\d{2})(\d{2})(\d{2})(?=$|[\s._\-\]】)）]|[一-鿿])/.exec(base)) &&
               validDateParts(parseInt(m[2], 10) <= 49
                   ? 2000 + parseInt(m[2], 10) : 1900 + parseInt(m[2], 10),
                 parseInt(m[3], 10), parseInt(m[4], 10)) &&
               (folder.show || cleanTitle(base.slice(0, m.index) +
                 (/[一-鿿]/.test(m[1]) ? m[1] : '')))) {
      /* title+YYMMDD episode inside a show/category folder (v1.8.8):
         "Running.Man.240107.720p" / 韓國綜藝/Running Man 240107 —
         the short-date fansub style used to fall out as a movie
         card per date (probed). Folder context only: a loose
         6-digit number is too ambiguous, and an impossible date
         (Show 123456, month 34) never matches. */
      var yy3 = parseInt(m[2], 10);
      var fy3 = folder.yearSeason && folder.yearSeason % 100 === yy3
        ? folder.yearSeason : (yy3 <= 49 ? 2000 + yy3 : 1900 + yy3);
      episode = fy3 * 10000 + parseInt(m[3], 10) * 100 + parseInt(m[4], 10);
      label = fy3 + '-' + m[3] + '-' + m[4];
      airDate = label;
      season = folder.yearSeason || fy3;
      titlePart = base.slice(0, m.index) +
        (/[一-鿿]/.test(m[1]) ? m[1] : '');
      rest = base.slice(m.index + m[0].length);
      confidence = 'high';
    } else if ((m = /(?:^|[\s._\-\[【(（])(SP|OVA|OAD)[\s._-]?(\d{1,2})?(?=$|[\s._\-\]】)）【（「『上中下前後])/i.exec(base)) &&
               (folder.show || cleanTitle(base.slice(0, m.index)))) {
      /* SP01 / OVA special: TMDB season 0, grouped with its show
         instead of dropping into 其他影片 as a fake movie */
      season = 0; episode = m[2] ? parseInt(m[2], 10) : 1;
      label = m[1].toUpperCase() === 'SP' ? '特別篇' : m[1].toUpperCase();
      if (m[2] && episode > 1) label += ' ' + episode;
      titlePart = base.slice(0, m.index); rest = base.slice(m.index + m[0].length);
      confidence = folder.show ? 'high' : 'medium';
    } else if ((m = /(特別篇|特别篇|番外篇|番外|總集篇|总集篇|特典映像|特典)\s*(\d{1,2})?/.exec(base)) &&
               (folder.show || cleanTitle(base.slice(0, m.index)))) {
      season = 0; episode = m[2] ? parseInt(m[2], 10) : 1;
      label = m[1].replace('特别', '特別').replace('总集', '總集');
      if (m[2] && episode > 1) label += ' ' + episode;
      titlePart = base.slice(0, m.index); rest = base.slice(m.index + m[0].length);
      confidence = folder.show ? 'high' : 'medium';
    } else if ((m = /\bPart[\s._-]?(\d{1,2})\b/i.exec(base)) && m.index > 0) {
      episode = parseInt(m[1], 10); season = folder.yearSeason || folder.season || 1;
      label = 'Part ' + episode;
      titlePart = base.slice(0, m.index); rest = base.slice(m.index + m[0].length);
      confidence = 'medium';
    } else if ((m = /(?:[\[【(（]\s*)?\b(Vol(?:ume)?|Disc|Disk|CD)[\s._-]?(\d{1,2})(?:\s*(?:of|\/)\s*\d{1,2})?(?:\s*[\]】)）])?/i.exec(base)) &&
               m.index > 0 && parseInt(m[2], 10) >= 1 &&
               cleanTitle(base.slice(0, m.index))) {
      /* split-volume marker (v1.10.17): 演唱會 Vol.1/Vol.2,
         電影 Disc 1 of 2 / Disc2, 電影 CD1 / [CD2], 動畫 VOL01 used
         to fall out as separate low-confidence movie cards with the
         marker polluting the title (and the TMDB search), so the
         second half never auto-played — while Part N already
         grouped (probed). Same treatment: one series card, parts in
         order. A real title must precede the marker (Vol.1 alone
         stays unrecognized), the number is 1-99 (Vol.0 / Vol.2024
         never match), and \b keeps Discography-style words out.
         Real episode markers (EP01 etc.) matched earlier branches
         and are unchanged. */
      episode = parseInt(m[2], 10);
      season = folder.yearSeason || folder.season || 1;
      label = (/^vol/i.test(m[1]) ? 'Vol'
        : /^cd$/i.test(m[1]) ? 'CD' : 'Disc') + ' ' + episode;
      titlePart = base.slice(0, m.index); rest = base.slice(m.index + m[0].length);
      confidence = 'medium';
    } else if ((m = /([上中下])\s*集/.exec(base)) && m.index > 0) {
      episode = { '上': 1, '中': 2, '下': 3 }[m[1]]; season = folder.yearSeason || folder.season || 1;
      label = m[1] + '集';
      titlePart = base.slice(0, m.index); rest = base.slice(m.index + m[0].length);
      confidence = 'medium';
    } else if ((m = /(前篇|後篇|后篇|前編|後編|后编|上篇|下篇|上編|下編|前集|後集|后集)(?=$|[\s._\-\[【(（「『\]】)）])/.exec(base)) &&
               m.index > 0 && cleanTitle(base.slice(0, m.index))) {
      /* standalone two-part marker (v1.10.12): 劇名 前篇/後篇,
         上篇/下篇, 前編/後編, 前集/後集 used to fall out as two
         separate movie cards with the marker polluting the title
         (and the TMDB search), so 後篇 never auto-played after
         前篇 — while bare 上集/下集 and Part N already grouped
         (probed). Same treatment: one series card, part 1 then 2.
         A real title must precede the marker （前篇 alone stays
         unrecognized), and a separator/bracket/end must follow
         it, so 前篇章-style titles never match. Numbered split
         episodes （第01集前篇） matched earlier branches and keep
         their episodePart label; 特別篇/番外篇 matched above. */
      episode = { '前篇': 1, '後篇': 2, '后篇': 2, '前編': 1, '後編': 2,
        '后编': 2, '上篇': 1, '下篇': 2, '上編': 1, '下編': 2,
        '前集': 1, '後集': 2, '后集': 2 }[m[1]];
      season = folder.yearSeason || folder.season || 1;
      label = m[1].replace('后', '後').replace('编', '編');
      titlePart = base.slice(0, m.index); rest = base.slice(m.index + m[0].length);
      confidence = 'medium';
    } else if ((m = /[\[【]\s*(\d{1,3})(?:v\d{1,2})?(?:\s*[-~+]\s*(\d{1,3}))?([A-Da-d])?\s*(?:END|完)?\s*[\]】]/i.exec(base))) {
      /* [Group] Show [01] — bracketed bare episode number; the
         double-episode [01-02] and final [12 END] forms used to
         fall out into 其他影片 as separate cards (v1.7.4) */
      episode = parseInt(m[1], 10); season = folder.yearSeason || folder.season || 1;
      episodeEnd = episodeRangeEnd(episode, m[2]);
      if (episodeEnd) label = '第' + episode + '-' + episodeEnd + '集';
      else if (m[3]) rest = m[3]; /* [01A] split part, read below */
      titlePart = base.slice(0, m.index);
      if (!m[3] || episodeEnd) rest = base.slice(m.index + m[0].length);
      confidence = folder.show ? 'high' : 'medium';
    } else if ((m = /[(（]\s*(\d{2,3})(?:\s*[-~]\s*(\d{2,3}))?([A-Da-d])?\s*[)）]/.exec(base)) &&
               (folder.show || cleanTitle(base.slice(0, m.index)))) {
      /* Show (01) / 某劇（01-02）— parenthesised episode (v1.7.4);
         2-3 digits only, so a (2024) year never matches */
      episode = parseInt(m[1], 10); season = folder.yearSeason || folder.season || 1;
      episodeEnd = episodeRangeEnd(episode, m[2]);
      if (episodeEnd) label = '第' + episode + '-' + episodeEnd + '集';
      else if (m[3]) rest = m[3]; /* (01A) split part, read below */
      titlePart = base.slice(0, m.index);
      if (!m[3] || episodeEnd) rest = base.slice(m.index + m[0].length);
      confidence = folder.show ? 'high' : 'medium';
    } else if ((m = /#\s*(\d{1,3})(?=$|[\s._\-\[【(（「『上中下前後]|[A-Da-d](?=$|[\s._\-\[【(（\]】)）]))/.exec(base)) &&
               (folder.show || cleanTitle(base.slice(0, m.index)))) {
      /* Show #01 — hash episode, common in anime packs (v1.7.4) */
      episode = parseInt(m[1], 10); season = folder.yearSeason || folder.season || 1;
      titlePart = base.slice(0, m.index); rest = base.slice(m.index + m[0].length);
      confidence = folder.show ? 'high' : 'medium';
    } else if ((m = /(?:第\s*([0-9]+|[零一二兩三四五六七八九十百廿卅]+)\s*季|(\d{1,2})(?:st|nd|rd|th)[\s._-]*Season|Season[\s._-]?(\d{1,2}|VIII|VII|VI|IV|IX|III|II|X|V|Ⅰ|Ⅱ|Ⅲ|Ⅳ|Ⅴ|Ⅵ|Ⅶ|Ⅷ|Ⅸ|Ⅹ)|(?:시즌|シーズン)[\s._-]?\d{1,2}|第\s*\d{1,2}\s*シーズン|(?:^|[\s._\-\[])S(\d{1,2}))[\s._\-]+(\d{1,3})(?:\s*[-~]\s*(\d{1,3}))?(?=$|[\s._\-\[【(（「『上中下前後])/i.exec(base)) &&
               (parseInt(m[5], 10) >= 1 || m[5].length >= 2) &&
               (folder.show || cleanTitle(base.slice(0, m.index)))) {
      /* 某劇 第二季 05 / Show S02 05 / Season 2 05-06 — explicit
         season then a bare episode with no E/集 marker (v1.7.4);
         the season word is the signal, so no folder is needed.
         S02E05 was already handled above; a 4-digit year after the
         season cannot match (the lookahead rejects digit tails). */
      season = seasonFromText(m[0]);
      episode = parseInt(m[5], 10);
      episodeEnd = episodeRangeEnd(episode, m[6]);
      if (episodeEnd) label = '第' + episode + '-' + episodeEnd + '集';
      titlePart = base.slice(0, m.index); rest = base.slice(m.index + m[0].length);
      confidence = 'high';
    } else if ((m = /(?:^|[\s._\-])(\d{2,3})\s*[-~]\s*(\d{2,3})(?=$|[\s._\-\[【(（「『上中下前後])/.exec(base)) &&
               episodeRangeEnd(parseInt(m[1], 10), m[2]) &&
               (seriesFolder || /^0\d/.test(m[1])) &&
               (folder.show || cleanTitle(base.slice(0, m.index)))) {
      /* 某劇 01-02 — bare double-episode range with no dash spaces
         or 集 marker (v1.7.4). Zero-padded or series-folder only:
         a loose 12-25 (month-day) stays untouched. */
      episode = parseInt(m[1], 10);
      episodeEnd = episodeRangeEnd(episode, m[2]);
      label = '第' + episode + '-' + episodeEnd + '集';
      season = seasonFromText(base) || folder.yearSeason || folder.season || 1;
      titlePart = base.slice(0, m.index); rest = base.slice(m.index + m[0].length);
      confidence = seriesFolder ? 'high' : 'medium';
    } else if ((m = /(?:^|[\s._\-])(\d{2,3})[\s._\-]+(?:480p|720p|1080p|2160p|4k|8k|web[\s._-]?dl|webrip|bluray|blu[\s._-]?ray|bdrip|brrip|hdrip|hdtv|dvdrip|remux|hevc|h[\s._]?26[45]|x26[45]|av1)(?=$|[\s._\-\[【(（「『上中下前後])/i.exec(base)) &&
               parseInt(m[1], 10) >= 1 &&
               [480, 720].indexOf(parseInt(m[1], 10)) < 0 &&
               (seriesFolder || /^0\d/.test(m[1]) ||
                /[㐀-鿿]/.test(base.slice(0, m.index))) &&
               (folder.show || cleanTitle(base.slice(0, m.index)))) {
      /* 某劇.01.1080p.WEB-DL / 某劇 10 720p — bare episode directly
         before a quality tag, the standard Chinese pack naming
         (v1.7.4); even inside its own show folder every episode
         used to become a separate card titled 某劇 01 with no
         next-episode. Guards against movie title-numbers: 2-3
         digits only (John Wick 4 / Inception 2010 never match),
         and a loose English title needs a zero-padded number, so
         Oceans.11.1080p / Apollo.13.1080p stay movies; a CJK
         title, a zero-padded number or a series folder is enough
         signal on its own. */
      episode = parseInt(m[1], 10);
      season = seasonFromText(base) || folder.yearSeason || folder.season || 1;
      titlePart = base.slice(0, m.index); rest = base.slice(m.index + m[0].length);
      confidence = seriesFolder ? 'high' : 'medium';
    } else if (/^\s*\d{1,4}\s*$/.test(base) && folder.show &&
               !/^(19|20)\d{2}$/.test(base.trim())) {
      /* bare "01.mkv" / "0001.mkv" inside a show folder (a bare year
         is a year, not an episode) */
      episode = parseInt(base, 10); season = folder.yearSeason || folder.season || 1;
      titlePart = ''; confidence = 'high';
    } else if ((m = /^(.+?)\s+-\s+(\d{2,4})(?:\s*[-~]\s*(\d{2,4}))?(?:v\d{1,2})?(?=$|[\s._\-\[【(（「『上中下前後]|[A-Da-d](?=$|[\s._\-\[【(（\]】)）]))/.exec(base)) &&
               parseInt(m[2], 10) >= 1 &&
               !(parseInt(m[2], 10) >= 1900 && parseInt(m[2], 10) <= 2099) &&
               [480, 720, 1080, 2160].indexOf(parseInt(m[2], 10)) < 0 &&
               normalizeTitle(cleanTitle(m[1])).length >= 2) {
      /* fansub dash episode (v1.6.9): "[字幕組] 某動畫 - 01 [1080p]",
         "Some Anime - 105" — the standard HK anime/drama pack naming.
         It needed no show folder, yet every episode used to become
         its own 其他影片 card titled "某動畫 01" with no next-episode.
         Guards: 2+ digits (a sequel "Movie - 2" stays a movie), not
         a year ("Show - 2010"), not a resolution ("Movie - 1080"),
         and a real title must precede the dash. Season comes from
         the folder/text when present, else season 1. */
      episode = parseInt(m[2], 10);
      if (m[3]) {
        var dashEnd = parseInt(m[3], 10);
        if (dashEnd > episode && dashEnd - episode <= 20) {
          episodeEnd = dashEnd; label = '第' + episode + '-' + dashEnd + '集';
        }
      }
      season = seasonFromText(base) || folder.yearSeason || folder.season || 1;
      titlePart = m[1]; rest = base.slice(m[0].length);
      confidence = folder.show || folder.category ? 'high' : 'medium';
    } else if ((m = /[\s._-](\d{1,3})(?:v\d{1,2})?[\s._-]*$/.exec(base.replace(/\[[^\]]*\]/g, '').replace(/【[^】]*】/g, '').trim())) &&
               folder.show) {
      /* trailing episode number, only trusted with a show-folder signal
         (otherwise "John Wick 4" style sequels stay movies) */
      episode = parseInt(m[1], 10); season = folder.yearSeason || folder.season || 1;
      titlePart = base.slice(0, base.lastIndexOf(m[1]));
      confidence = 'medium';
    }
    /* split episode part (v1.9.1): 第01集上/下, EP01上集, E01下,
       S01E01 上, 第01集前編/後編 used to parse as the SAME episode
       (or, for E01上, no episode at all), so both halves showed as
       two identical 第1集 rows and auto-next after 上 skipped 下
       straight to episode 2 (probed). The part word must be the
       first thing after the episode marker and be followed by a
       separator/bracket/end (or carry its own 集/編/篇), so
       第01集上映版 / E01 上海篇 never become a part. A double-
       episode range, a date episode and season-0 specials keep
       their own labels and never take a part. Fullwidth brackets
       after a marker (EP01【1080p】, 01集【中字】) likewise used
       to drop the file out of series parsing entirely. */
    if (episode != null && !episodeEnd && !airDate && season !== 0) {
      var pm = /^[\s._\-]*(上|中|下)(?:集|編|篇)?(?=$|[\s._\-\[【(（「『\]】)）])/
                 .exec(rest) ||
               /^[\s._\-]*(前編|後編|前篇|後篇|上編|下編|上篇|下篇)(?=$|[\s._\-\[【(（「『\]】)）])/
                 .exec(rest);
      if (pm) {
        episodePart = { '上': 1, '中': 2, '下': 3, '前編': 1, '後編': 2,
          '前篇': 1, '後篇': 2, '上編': 1, '下編': 2, '上篇': 1,
          '下篇': 2 }[pm[1]] || 0;
        if (episodePart && !label)
          label = '第' + episode + '集（' + pm[1] + '）';
      } else if ((pm = /^[\s._\-]*\(?(?:Part|PT)[\s._\-]?(\d{1,2})\)?(?=$|[\s._\-\[【(（「『\]】)）])/i
                   .exec(rest)) && parseInt(pm[1], 10) >= 1) {
        /* Part N / PT N AFTER an episode marker (v1.10.22):
           S01E01 Part 1 / EP01 Part2 / 第01集 Part 1 used to parse
           as the same whole episode twice — two identical 第1集
           rows, auto-next after Part 1 could skip Part 2 (probed).
           Standalone 電影 Part 1 keeps its own branch above;
           Part 0 never becomes a part. */
        episodePart = parseInt(pm[1], 10);
        if (!label) label = '第' + episode + '集（Part ' + episodePart + '）';
      } else if ((pm = /^([A-Da-d])(?=$|[\s._\-\[【(（「『\]】)）])/
                   .exec(rest))) {
        /* glued letter split (v1.10.22): EP01A/EP01B, S01E01A,
           第01集A, [01A] used to fall out as separate 其他影片
           cards (or, for 第01集A, an unlabelled duplicate 第1集),
           so B never auto-played after A (probed). The letter must
           be glued to the marker and followed by a separator/end,
           so EP01ABC / 第01集A面 / a separated title word never
           become a part; E-Z suffixes stay unguessed. */
        episodePart = pm[1].toUpperCase().charCodeAt(0) - 64;
        if (!label)
          label = '第' + episode + '集（' + pm[1].toUpperCase() + '）';
      }
    }
    if (episode != null && !airDate) {
      /* E001.100711 -> absolute ep 1, aired 2010-07-11 (YYMMDD);
         also E001.20100711. The date is never an episode number. */
      var dm = /(?:^|[._\-\s])((?:19|20)\d{2})(\d{2})(\d{2})(?=$|[._\-\s])/.exec(rest) ||
               /(?:^|[._\-\s])(\d{2})(\d{2})(\d{2})(?=$|[._\-\s])/.exec(rest);
      if (dm) {
        var yy = parseInt(dm[1], 10), mo = parseInt(dm[2], 10),
            dd = parseInt(dm[3], 10);
        var fullYear = dm[1].length === 4 ? yy
          : (folder.yearSeason && folder.yearSeason % 100 === yy
              ? folder.yearSeason : (yy <= 49 ? 2000 + yy : 1900 + yy));
        if (mo >= 1 && mo <= 12 && dd >= 1 && dd <= 31) {
          airDate = fullYear + '-' + dm[2] + '-' + dm[3];
          if (!label) label = airDate;
        }
      }
    }
    if (episode != null && !airDate) {
      /* date BEFORE the episode marker (v1.9.6): 綜藝大集合
         20241201 第730期 / Running Man 241201 E730 / Show
         20241201 S01E05 kept the date inside the title, so every
         dated episode became its own series card (5 files of 2
         shows grouped as 5 one-episode cards, probed) and the
         TMDB search carried the date. The date after the marker
         was already read as airDate above; do the same for the
         title side. Guards: a real calendar date only
         (20241301 / 123456 stay in the title), an explicit
         episode marker must exist (a loose dated movie file is
         untouched), and a non-empty title must remain. */
      var tm = /(?:^|[\s._\-\[【(（])((?:19|20)\d{2})[._\-](\d{1,2})[._\-](\d{1,2})(?=$|[\s._\-\]】)）])/.exec(titlePart) ||
               /(?:^|[\s._\-\[【(（]|[一-鿿])((?:19|20)\d{2})(\d{2})(\d{2})(?=$|[\s._\-\]】)）]|[一-鿿])/.exec(titlePart) ||
               /(?:^|[\s._\-\[【(（]|[一-鿿])(\d{2})(\d{2})(\d{2})(?=$|[\s._\-\]】)）]|[一-鿿])/.exec(titlePart);
      if (tm) {
        var tyy = parseInt(tm[1], 10), tmo = parseInt(tm[2], 10),
            tdd = parseInt(tm[3], 10);
        var tfy = tm[1].length === 4 ? tyy
          : (folder.yearSeason && folder.yearSeason % 100 === tyy
              ? folder.yearSeason : (tyy <= 49 ? 2000 + tyy : 1900 + tyy));
        var stripped = titlePart.slice(0, tm.index) + ' ' +
          titlePart.slice(tm.index + tm[0].length);
        if (validDateParts(tfy, tmo, tdd) && cleanTitle(stripped)) {
          airDate = tfy + '-' + (tmo < 10 ? '0' : '') + tmo + '-' +
            (tdd < 10 ? '0' : '') + tdd;
          if (!label) label = airDate;
          titlePart = stripped;
        }
      }
    }
    var year = null;
    if (!(label && /^\d{4}-/.test(label))) {
      /* last year token wins, so "1917.2019" -> title 1917, year 2019 */
      var years = [], yre = /(?:^|[\s._\-\(（\[])((?:19|20)\d{2})(?=$|[\s._\-\)）\]])/g, ym;
      var scanText = titlePart + ' ' + rest;
      while ((ym = yre.exec(scanText))) years.push(parseInt(ym[1], 10));
      if (years.length > 1) year = years[years.length - 1];
      else if (years.length === 1 &&
               cleanTitle(titlePart.replace(String(years[0]), ' '))) year = years[0];
      else if (years.length === 1 && episode != null) year = years[0];
    }
    if (episode != null) titlePart = stripSeasonPhrase(titlePart);
    var title = cleanTitle(titlePart);
    /* folder show name wins when filename title is missing/weak, and is
       used for grouping episodes of the same show across formats */
    var folderTitle = folder.show ? cleanTitle(folder.show) : '';
    if (folderTitle && (isWeakTitle(title) || !title) &&
        (episode != null || isPureNumericTitle(title))) title = folderTitle;
    if (!title) title = cleanTitle(base) || base;
    if (episode == null && year) confidence = 'high';
    /* edition label (v1.7.9): movies only — an episode file's
       導演剪輯版 tag must not split a series; the folder counts
       too ("Alien Directors Cut/movie.mkv") */
    var edition = episode == null
      ? editionLabelIn(base + ' ' + (folder.segments || []).join(' '))
      : '';
    /* no episode + no year: unrecognized -> 其他影片 row, still playable */
    return { title: title, year: year, season: season, episode: episode,
             edition: edition,
             episodeLabel: label, episodeEnd: episodeEnd, airDate: airDate,
             episodePart: episodePart,
             type: episode != null ? 'series' : 'movie',
             confidence: confidence, folderTitle: folderTitle,
             folderSeason: folder.season,
             folderYearSeason: folder.yearSeason,
             category: folder.category };
  }
  /* Group drive items into series (with seasons), movies and others.
     Episodes merge by normalized title, or by shared show folder when
     filenames use different formats/languages for the same show. */
  function groupLibrary(items) {
    var byKey = {}, order = [];
    (items || []).forEach(function (item) {
      if (!isVideo(item)) return;
      var parentPath = item.parentReference &&
        (item.parentReference.path || item.parentReference.name) || '';
      var p = parseFilename(item.name, parentPath);
      var key;
      if (p.type === 'series' && p.folderTitle) {
        key = 'series|folder|' + normalizeTitle(p.folderTitle);
      } else {
        /* edition in the key (v1.7.9): 戲院版 and 導演剪輯版 of the
           same film stay two playable cards, not one merged entry
           where only the bigger file can be played */
        key = p.type + '|' + normalizeTitle(p.title) + '|' + (p.year || '') +
          (p.edition ? '|' + p.edition : '');
      }
      var entry = byKey[key];
      if (!entry) {
        entry = byKey[key] = { key: key, type: p.type,
          title: cleanDisplayTitle(p.title), altTitle: '', altTitles: [],
          year: p.year, seasons: {}, episodes: [], item: null,
          count: 0, latestAt: 0, confidence: p.confidence,
          accounts: [], epKeys: {}, items: [],
          folderTitle: p.folderTitle || '',
          edition: p.edition || '',
          categoryHint: p.category || '' };
        order.push(entry);
      }
      if (p.type === 'series' && p.folderTitle &&
          normalizeTitle(entry.title) !==
            normalizeTitle(cleanDisplayTitle(p.folderTitle)) &&
          entry.count === 0) entry.title = cleanDisplayTitle(p.folderTitle);
      /* retain other-language / filename titles for TMDB search+matching
         (e.g. folder 男親女愛 + filename War Of The Genders) */
      [p.title, p.folderTitle].forEach(function (cand) {
        var c = cand && cleanDisplayTitle(cand);
        if (c && !isWeakTitle(c) && !titlesSimilar(c, entry.title) &&
            !entry.altTitles.some(function (a) {
              return titlesSimilar(a, c); }))
          entry.altTitles.push(c);
      });
      entry.altTitle = entry.altTitles[0] || '';
      if (!entry.year && p.year) entry.year = p.year;
      if (!entry.folderTitle && p.folderTitle)
        entry.folderTitle = p.folderTitle;
      entry.items.push(item);
      if (!entry.categoryHint && p.category) entry.categoryHint = p.category;
      var at = Date.parse(item.lastModifiedDateTime || '') || 0;
      if (at > entry.latestAt) entry.latestAt = at;
      if (item._accountName &&
          entry.accounts.indexOf(item._accountName) < 0)
        entry.accounts.push(item._accountName);
      if (p.type === 'series') {
        var rec = { item: item,
                    season: p.season != null ? p.season : 1,
                    episode: p.episode, episodeEnd: p.episodeEnd || null,
                    part: p.episodePart || 0,
                    label: p.episodeLabel || '', airDate: p.airDate || '',
                    parsed: p };
        /* same episode in two accounts: one row, keep the bigger file,
           playback uses that file's own account token */
        var epKey = rec.season + '|' + rec.episode +
          (rec.part ? '|p' + rec.part : '');
        var dup = entry.epKeys[epKey];
        if (dup && dup.item._accountId && item._accountId &&
            dup.item._accountId !== item._accountId) {
          if ((item.size || 0) > (dup.item.size || 0)) dup.item = item;
        } else {
          entry.count++;
          if (!dup) entry.epKeys[epKey] = rec;
          (entry.seasons[rec.season] = entry.seasons[rec.season] || []).push(rec);
          entry.episodes.push(rec);
        }
      } else {
        entry.count++;
        if (!entry.item || (item.size || 0) > (entry.item.size || 0))
          entry.item = item;
      }
    });
    /* Merge same show split across series keys (v1.10.42): a loose
       not-yet-filed episode ("Running Man E730" at the root, or a
       date-named episode loose in 韓國綜藝） keyed by title while the
       filed episodes key by show folder, so the library showed two
       identical Running Man cards and auto-next stopped at the card
       boundary (probed). Series entries sharing a normalized title,
       folder title or alt title merge when their years are
       compatible (equal or one unknown — different-year remakes
       stay apart, and a same-named film is not a series entry so it
       never merges). A duplicate episode keeps the bigger file. */
    var seriesGroups = [];
    function seriesNames(e) {
      var seen = {}, out = [];
      [e.title, e.folderTitle].concat(e.altTitles || [])
        .forEach(function (t) {
          var k = t && normalizeTitle(t);
          if (k && !seen[k]) { seen[k] = 1; out.push(k); }
        });
      return out;
    }
    order.forEach(function (e) {
      if (e.type !== 'series') return;
      var names = seriesNames(e), group = null;
      seriesGroups.forEach(function (g) {
        if (!group && (!g.year || !e.year || g.year === e.year) &&
            names.some(function (k) { return g.names[k]; }))
          group = g;
      });
      if (!group) {
        group = { members: [], names: {}, year: null };
        seriesGroups.push(group);
      }
      group.members.push(e);
      names.forEach(function (k) { group.names[k] = 1; });
      if (!group.year && e.year) group.year = e.year;
    });
    var mergedAway = [];
    seriesGroups.forEach(function (g) {
      if (g.members.length < 2) return;
      /* the filed show-folder card is the host (its title/category
         are the curated ones); a loose episode never renames it */
      var host = g.members.slice().sort(function (a, b) {
        return (!!b.folderTitle - !!a.folderTitle) ||
          b.episodes.length - a.episodes.length;
      })[0];
      g.members.forEach(function (e) {
        if (e === host) return;
        mergedAway.push(e);
        e.episodes.forEach(function (rec) {
          var epKey = rec.season + '|' + rec.episode +
            (rec.part ? '|p' + rec.part : '');
          var dup = host.epKeys[epKey];
          if (dup) {
            if ((rec.item.size || 0) > (dup.item.size || 0))
              dup.item = rec.item;
            return;
          }
          host.epKeys[epKey] = rec;
          (host.seasons[rec.season] = host.seasons[rec.season] || [])
            .push(rec);
          host.episodes.push(rec);
        });
        e.items.forEach(function (it) {
          if (host.items.indexOf(it) < 0) host.items.push(it);
        });
        (e.accounts || []).forEach(function (a) {
          if (host.accounts.indexOf(a) < 0) host.accounts.push(a);
        });
        [e.title].concat(e.altTitles || []).forEach(function (cand) {
          if (cand && !isWeakTitle(cand) &&
              !titlesSimilar(cand, host.title) &&
              !host.altTitles.some(function (a) {
                return titlesSimilar(a, cand); }))
            host.altTitles.push(cand);
        });
        if (!host.year && e.year) host.year = e.year;
        if (!host.folderTitle && e.folderTitle)
          host.folderTitle = e.folderTitle;
        if (!host.categoryHint && e.categoryHint)
          host.categoryHint = e.categoryHint;
        if (e.latestAt > host.latestAt) host.latestAt = e.latestAt;
        if (e.item && (!host.item ||
            (e.item.size || 0) > (host.item.size || 0)))
          host.item = e.item;
      });
      host.altTitle = host.altTitles[0] || '';
      host.count = host.episodes.length;
    });
    if (mergedAway.length)
      order = order.filter(function (e) {
        return mergedAway.indexOf(e) < 0;
      });
    /* Dedupe same show split across keys (Running Man two cards):
       a non-series entry sharing the show folder/title with a series
       entry is folded into it as episodes — episode structure must
       never also appear as a movie/other card. A same-named film in
       a different folder (no shared folder signal) stays separate. */
    var seriesByFolder = {};
    order.forEach(function (e) {
      if (e.type !== 'series') return;
      [e.folderTitle, e.title].forEach(function (t) {
        if (t) seriesByFolder[normalizeTitle(t)] = e;
      });
    });
    order = order.filter(function (e) {
      if (e.type === 'series') return true;
      var host = (e.folderTitle &&
        seriesByFolder[normalizeTitle(e.folderTitle)]) || null;
      if (!host || host === e) return true;
      e.items.forEach(function (it) {
        if (host.items.indexOf(it) < 0) host.items.push(it);
        var pp = parseFilename(it.name,
          it.parentReference && it.parentReference.path);
        var sn = pp.season != null ? pp.season
          : (pp.folderYearSeason || pp.folderSeason || 1);
        var ep = pp.episode;
        if (ep == null) {
          ep = 1;
          while (host.epKeys[sn + '|' + ep]) ep++;
        }
        var epKey = sn + '|' + ep +
          (pp.episodePart ? '|p' + pp.episodePart : '');
        var dup = host.epKeys[epKey];
        if (dup) {
          if ((it.size || 0) > (dup.item.size || 0)) dup.item = it;
          return;
        }
        var rec = { item: it, season: sn, episode: ep,
          episodeEnd: pp.episodeEnd || null, part: pp.episodePart || 0,
          label: pp.episodeLabel || '', airDate: pp.airDate || '',
          parsed: pp };
        host.epKeys[epKey] = rec;
        (host.seasons[sn] = host.seasons[sn] || []).push(rec);
        host.episodes.push(rec);
      });
      host.count = host.episodes.length;
      (e.accounts || []).forEach(function (a) {
        if (host.accounts.indexOf(a) < 0) host.accounts.push(a);
      });
      return false;
    });
    var series = [], movies = [], others = [];
    order.forEach(function (e) {
      /* Structural promotion: many distinct files under one show
         folder merged into a single "movie" entry (e.g. date-named
         Running Man episodes) IS a series, whatever the filenames
         failed to say. Rebuild episodes in natural name order so
         next-episode / TMDB-TV / category all see the structure.
         Distinct names required, so duplicate copies of one movie
         across accounts never promote. */
      if (e.type !== 'series' && e.folderTitle && e.items.length >= 5) {
        var distinct = {};
        e.items.forEach(function (it) { distinct[it.name] = 1; });
        if (Object.keys(distinct).length >= 5 &&
            normalizeTitle(e.folderTitle) === normalizeTitle(e.title)) {
          e.type = 'series'; e.confidence = 'high'; e.item = null;
          var sorted = e.items.slice().sort(function (a, b) {
            var pa = (a.parentReference && a.parentReference.path) || '';
            var pb = (b.parentReference && b.parentReference.path) || '';
            return pathCompare(pa, pb) || titleCompare(a.name, b.name);
          });
          var seqBySeason = {};
          sorted.forEach(function (it) {
            var pp = parseFilename(it.name,
              it.parentReference && it.parentReference.path);
            var sn = pp.season != null ? pp.season
              : (pp.folderYearSeason || pp.folderSeason || 1);
            seqBySeason[sn] = (seqBySeason[sn] || 0) + 1;
            var rec = { item: it, season: sn,
              episode: pp.episode != null ? pp.episode : seqBySeason[sn],
              episodeEnd: pp.episodeEnd || null,
              part: pp.episodePart || 0,
              label: pp.episodeLabel || '', airDate: pp.airDate || '',
              parsed: pp };
            var epKey = rec.season + '|' + rec.episode +
              (rec.part ? '|p' + rec.part : '');
            var dup = e.epKeys[epKey];
            if (dup) {
              if ((it.size || 0) > (dup.item.size || 0)) dup.item = it;
              return;
            }
            e.epKeys[epKey] = rec;
            (e.seasons[sn] = e.seasons[sn] || []).push(rec);
            e.episodes.push(rec);
          });
          e.count = e.episodes.length;
        }
      }
      Object.keys(e.seasons).forEach(function (sn) {
        e.seasons[sn].sort(function (a, b) {
          return a.episode - b.episode || (a.part || 0) - (b.part || 0); });
      });
      e.episodes.sort(function (a, b) {
        return seasonSortKey(a.season) - seasonSortKey(b.season) ||
          a.episode - b.episode || (a.part || 0) - (b.part || 0); });
      e.seasonList = Object.keys(e.seasons).map(Number)
        .sort(function (a, b) { return seasonSortKey(a) - seasonSortKey(b); });
      e.hasYearSeasons = e.seasonList.some(isYearSeason);
      if (!e.categoryHint && e.hasYearSeasons) e.categoryHint = '綜藝';
      if (e.type === 'series') series.push(e);
      else if (e.confidence === 'low') others.push(e);
      else movies.push(e);
    });
    function byTitle(a, b) {
      return titleCompare(a.title, b.title);
    }
    series.sort(byTitle); movies.sort(byTitle); others.sort(byTitle);
    return { series: series, movies: movies, others: others,
             all: series.concat(movies, others) };
  }
  function stripHtml(html) {
    return String(html || '').replace(/<[^>]*>/g, ' ')
      .replace(/&amp;/g, '&').replace(/&quot;/g, '"').replace(/&#39;/g, "'")
      .replace(/\s+/g, ' ').trim();
  }
  function parseTvMaze(show) {
    if (!show || !show.id) return null;
    var eps = {};
    var embedded = show._embedded && show._embedded.episodes;
    (embedded || []).forEach(function (ep) {
      eps[ep.season + '_' + ep.number] = { name: ep.name || '',
        still: (ep.image && (ep.image.medium || ep.image.original)) || '',
        summary: stripHtml(ep.summary) };
    });
    return { source: 'tvmaze', id: show.id, name: show.name || '',
      poster: (show.image && (show.image.original || show.image.medium)) || '',
      backdrop: '', summary: stripHtml(show.summary),
      genres: show.genres || [], rating: (show.rating && show.rating.average) || null,
      year: show.premiered ? parseInt(show.premiered.slice(0, 4), 10) : null,
      episodes: eps };
  }
  function parseItunes(data, year) {
    var results = (data && data.results) || [];
    if (!results.length) return null;
    var best = results[0];
    if (year) {
      for (var i = 0; i < results.length; i++) {
        if (results[i].releaseDate &&
            parseInt(results[i].releaseDate.slice(0, 4), 10) === year) {
          best = results[i]; break;
        }
      }
    }
    var art = best.artworkUrl100 || best.artworkUrl60 || '';
    art = art.replace(/\/\d+x\d+bb\./, '/600x900bb.');
    return { source: 'itunes', id: best.trackId || null,
      name: best.trackName || '', poster: art, backdrop: '',
      summary: best.longDescription || best.shortDescription || '',
      genres: best.primaryGenreName ? [best.primaryGenreName] : [],
      rating: null,
      year: best.releaseDate ? parseInt(best.releaseDate.slice(0, 4), 10) : null,
      episodes: {} };
  }

  /* ----- metadata matching / parsing (pure, tested) ----- */
  function titleSimilarity(a, b) {
    var x = normalizeTitle(a), y = normalizeTitle(b);
    if (!x || !y) return 0;
    if (x === y) return 1;
    if (x.indexOf(y) >= 0 || y.indexOf(x) >= 0)
      return Math.min(x.length, y.length) / Math.max(x.length, y.length);
    var sx = {}, sy = {}, inter = 0, i, c;
    for (i = 0; i < x.length - 1; i++) sx[x.substr(i, 2)] = 1;
    for (i = 0; i < y.length - 1; i++) sy[y.substr(i, 2)] = 1;
    Object.keys(sx).forEach(function (k) { if (sy[k]) inter++; });
    var total = Object.keys(sx).length + Object.keys(sy).length;
    return total ? (2 * inter) / total : 0;
  }
  function tmdbImage(path, size) {
    return path ? 'https://image.tmdb.org/t/p/' + (size || 'w500') + path : '';
  }
  /* Space-separated title chunks, deduped simp/trad-aware:
     "男亲女爱 男親女愛" -> ["男親女愛"] */
  function titleChunks(title) {
    var out = [];
    String(title || '').split(/\s+/).filter(Boolean).forEach(function (part) {
      var c = cleanDisplayTitle(part);
      if (c && !out.some(function (o) { return titlesSimilar(o, c); }))
        out.push(c);
    });
    return out;
  }
  /* Best token-level similarity: a duplicated query title still contains
     the exact title as one chunk. Short latin words (War/Of/The) are not
     trusted as tokens, to avoid false matches. */
  function tokenSimilarity(a, b) {
    var best = titleSimilarity(cleanDisplayTitle(a), cleanDisplayTitle(b));
    [a, b].forEach(function (side, idx) {
      var other = idx === 0 ? b : a;
      titleChunks(side).forEach(function (chunk) {
        var n = normalizeTitle(chunk);
        var cjk = /[\u3400-\u9fff]/.test(chunk);
        if (n.length < (cjk ? 2 : 4)) return;
        best = Math.max(best, titleSimilarity(chunk, other));
        titleChunks(other).forEach(function (ochunk) {
          if (normalizeTitle(ochunk).length >= 2)
            best = Math.max(best, titleSimilarity(chunk, ochunk));
        });
      });
    });
    return best;
  }
  /* Episode structure is decisive for metadata kind: anything with
     episodes / seasons / many files under one show folder is TV and
     must NEVER be matched against TMDB movies (Running Man 137 eps
     matched the US film The Running Man / 逃亡遊戲, 2026-12-29). */
  function hasEpisodeStructure(entry) {
    if (!entry) return false;
    if (entry.type === 'series') return true;
    if ((entry.episodes || []).length > 1) return true;
    if ((entry.seasonList || []).length > 1) return true;
    if ((entry.count || 0) >= 5 && entry.folderTitle) return true;
    return false;
  }
  function tmdbKindForEntry(entry) {
    return hasEpisodeStructure(entry) ? 'tv' : 'movie';
  }
  /* A TMDB result/detail must structurally be the kind we asked for:
     media_type (search/multi, detail) wins when present; TV carries
     name/first_air_date/season counts, movies title/release_date.
     A movie-shaped result can never satisfy a TV entry. */
  function isValidTmdbResult(r, kind) {
    if (!r || !r.id) return false;
    if (r.media_type) return r.media_type === kind;
    var tvShape = !!(r.first_air_date || r.number_of_seasons ||
      r.number_of_episodes || (r.name && !r.title));
    var movieShape = !!(r.release_date || r.runtime ||
      (r.title && !r.name));
    if (kind === 'tv') return tvShape && !movieShape;
    return movieShape && !tvShape;
  }
  /* Cached/fallback meta must match the entry structure: a movie
     meta (TMDB kind movie, iTunes) on a series entry is a wrong
     match and is discarded/refetched, never displayed or classified. */
  function metaMatchesEntry(entry, meta) {
    if (!meta || meta.notFound) return true;
    var series = hasEpisodeStructure(entry);
    if (meta.kind) return series ? meta.kind === 'tv'
                                 : meta.kind === 'movie';
    if (meta.source === 'itunes') return !series;
    if (meta.source === 'tvmaze') return series;
    return true;
  }
  /* Wikipedia fallback: a series entry must not take a film page
     (Running Man -> 逃亡遊戲 film) and vice versa. */
  function validateWikipediaMeta(entry, meta) {
    if (!meta) return null;
    var text = (meta.name || '') + ' ' + (meta.summary || '');
    var filmish = /電影|影片|film|movie/i.test(text);
    var tvish = /電視|綜藝|劇集|電視劇|television|tv series|variety|sitcom/i
      .test(text);
    if (hasEpisodeStructure(entry) && filmish && !tvish) return null;
    if (!hasEpisodeStructure(entry) && tvish && !filmish) return null;
    return meta;
  }
  /* Pick a TMDB search result only on a confident title (+year) match,
     so a wrong poster is never attached to a weakly-matching title.
     Exception: a search returning exactly ONE result whose year matches
     (or does not conflict) is accepted on moderate similarity — TMDB
     already narrowed it down (e.g. 男亲女爱 男親女愛 -> 男親女愛). */
  function pickTmdbMatchDiag(results, title, year, opts) {
    var titles = (Array.isArray(title) ? title : [title]).filter(function (t) {
      if (!isWeakTitle(t)) return true;
      /* numeric movie titles (1917) only with a year to verify against;
         "10"/"2010" as a show title never matches anything */
      return !!year && /^\d{3,}$/.test(normalizeTitle(t)) &&
        parseInt(normalizeTitle(t), 10) !== year;
    });
    if (!titles.length) return { hit: null, best: null };
    var pool = (results || []).filter(function (r) {
      return !opts || !opts.kind || isValidTmdbResult(r, opts.kind);
    });
    var best = null, bestScore = -1;
    pool.forEach(function (r) {
      var names = [r.name, r.original_name, r.title, r.original_title]
        .concat(r._altTitles || []);
      var sim = 0, simName = '';
      titles.forEach(function (t) {
        names.forEach(function (n) {
          if (!n || !t) return;
          var v = tokenSimilarity(t, n);
          if (v > sim) { sim = v; simName = n; }
        });
      });
      var rYear = parseInt(String(r.first_air_date || r.release_date || '')
        .slice(0, 4), 10) || null;
      var yearOk = !year || !rYear || Math.abs(year - rYear) <= 1;
      var score = sim + (year && rYear === year ? 0.15 : 0) +
        Math.min(0.05, (r.popularity || 0) / 2000);
      if (!yearOk) score -= 0.3;
      if (score > bestScore) {
        bestScore = score;
        best = { r: r, sim: sim, year: rYear, yearOk: yearOk,
                 name: simName || r.name || r.title || '' };
      }
    });
    if (!best) return { hit: null, best: null };
    var allowSingle = !opts || opts.allowSingle !== false;
    if (best.sim >= 0.72) return { hit: best.r, best: best };
    if (best.sim >= 0.55 && year && best.year === year)
      return { hit: best.r, best: best };
    if (allowSingle && pool.length === 1 && best.yearOk &&
        best.sim >= 0.3 && titles.some(function (t) {
          return normalizeTitle(t).length >= 4 ||
                 /[\u3400-\u9fff]/.test(t); }))
      return { hit: best.r, best: best };
    return { hit: null, best: best };
  }
  function pickTmdbMatch(results, title, year, opts) {
    return pickTmdbMatchDiag(results, title, year, opts).hit;
  }
  /* Titles to search TMDB with: cleaned display title, each deduped
     CJK chunk separately, and retained alt titles (original English
     filename title). Never the duplicated simp+trad string. */
  function searchTitles(entry) {
    var out = [];
    function add(t) {
      var c = t && cleanDisplayTitle(t);
      if (c && !isWeakTitle(c) &&
          !out.some(function (o) { return titlesSimilar(o, c); }))
        out.push(c);
    }
    add(entry && entry.title);
    titleChunks(entry && entry.title).forEach(function (chunk) {
      if (/[\u3400-\u9fff]/.test(chunk)) add(chunk);
    });
    add(entry && entry.altTitle);
    ((entry && entry.altTitles) || []).forEach(add);
    return out;
  }
  /* TMDB localizes name/original_name, so an English filename title
     (War Of The Genders) searched in zh-HK returns a Chinese-named
     result (男親女愛) that title-similarity alone rejects. Search in
     several languages, with and without the year filter; en-US makes
     TMDB return the English name, which then matches. */
  function tmdbSearchVariants(entry) {
    var kind = tmdbKindForEntry(entry);
    var titles = searchTitles(entry);
    var out = [], seen = {};
    titles.forEach(function (title) {
      ['zh-HK', 'en-US', 'zh-TW'].forEach(function (lang) {
        [true, false].forEach(function (withYear) {
          if (withYear && !entry.year) return;
          var params = { query: title, language: lang,
            include_adult: 'false' };
          if (withYear)
            params[kind === 'tv' ? 'first_air_date_year' : 'year'] =
              entry.year;
          var k = JSON.stringify(params);
          if (!seen[k]) { seen[k] = 1; out.push(params); }
        });
      });
    });
    return out;
  }
  function parseTmdb(r, kind) {
    if (!r || !r.id) return null;
    if (kind && !isValidTmdbResult(r, kind)) return null;
    if (!kind) kind = isValidTmdbResult(r, 'tv') ? 'tv' : 'movie';
    var date = r.first_air_date || r.release_date || '';
    return { source: 'tmdb', id: r.id, kind: kind,
      name: r.name || r.title || '',
      originalName: r.original_name || r.original_title || '',
      poster: tmdbImage(r.poster_path, 'w500'),
      backdrop: tmdbImage(r.backdrop_path, 'w1280'),
      summary: r.overview || '',
      genres: (r.genres || []).map(function (g) { return g.name; }).filter(Boolean),
      genreIds: r.genre_ids || (r.genres || []).map(function (g) { return g.id; }),
      origin: r.origin_country || (r.production_countries || [])
        .map(function (c) { return c.iso_3166_1; }).filter(Boolean),
      language: r.original_language || '',
      rating: r.vote_average ? Math.round(r.vote_average * 10) / 10 : null,
      year: date ? parseInt(date.slice(0, 4), 10) : null,
      episodes: {}, seasonsLoaded: {} };
  }
  function parseTmdbSeason(data) {
    var eps = {};
    ((data && data.episodes) || []).forEach(function (ep) {
      eps[ep.season_number + '_' + ep.episode_number] = {
        name: ep.name || '', summary: ep.overview || '',
        still: tmdbImage(ep.still_path, 'w300'),
        airDate: ep.air_date || '', runtime: ep.runtime || null };
    });
    return eps;
  }
  function mergeEpisodeMeta(base, extra) {
    var out = {};
    [base || {}, extra || {}].forEach(function (src) {
      Object.keys(src).forEach(function (k) {
        var cur = out[k] || {}, inc = src[k] || {};
        out[k] = { name: inc.name || cur.name || '',
          summary: inc.summary || cur.summary || '',
          still: inc.still || cur.still || '',
          airDate: inc.airDate || cur.airDate || '',
          runtime: inc.runtime || cur.runtime || null };
      });
    });
    return out;
  }
  function parseWikipedia(data, title) {
    var pages = data && data.query && data.query.pages;
    if (!pages) return null;
    var list = Object.keys(pages).map(function (k) { return pages[k]; })
      .filter(function (pg) { return pg && pg.pageid && !pg.missing; });
    if (!list.length) return null;
    list.sort(function (a, b) {
      return titleSimilarity(title, b.title) - titleSimilarity(title, a.title);
    });
    var pg = list[0];
    if (title && titleSimilarity(title, pg.title) < 0.5) return null;
    var img = (pg.original && pg.original.source) ||
              (pg.thumbnail && pg.thumbnail.source) || '';
    return { source: 'wikipedia', id: pg.pageid, name: pg.title || '',
      originalName: '', poster: img, backdrop: '',
      summary: stripHtml(pg.extract || ''), genres: [], rating: null,
      year: null, episodes: {} };
  }
  function wikipediaUrl(title, lang) {
    return 'https://' + (lang || 'zh') + '.wikipedia.org/w/api.php?action=query' +
      '&format=json&origin=*&redirects=1&generator=search&gsrlimit=3' +
      '&gsrsearch=' + encodeURIComponent(title) +
      '&prop=pageimages|extracts&piprop=original|thumbnail&pithumbsize=600' +
      '&explaintext=1&exintro=1&exchars=1200';
  }
  function titleHue(title) {
    var h = 0, t = String(title || '');
    for (var i = 0; i < t.length; i++) h = (h * 31 + t.charCodeAt(i)) % 360;
    return h;
  }

  /* --- cover fallbacks / title dedupe / meta cache versioning --- */
  function entryThumb(entry) {
    if (!entry) return '';
    if (entry.item) { var t = thumbUrl(entry.item); if (t) return t; }
    var eps = entry.episodes || [];
    for (var i = 0; i < eps.length; i++) {
      var u = thumbUrl(eps[i].item);
      if (u) return u;
    }
    return '';
  }
  /* Series/movie poster must be the official artwork (TMDB/Wikipedia/
     TVMaze/iTunes). An episode thumbnail is NOT a series poster; with
     no official artwork the UI shows a title tile instead. Episode
     stills still fall back to the file thumbnail. */
  function posterFor(entry, meta) {
    return (meta && meta.poster) || '';
  }
  function episodeStill(rec, epMeta) {
    return (epMeta && epMeta.still) || thumbUrl(rec && rec.item) || '';
  }
  var SIMP_TO_TRAD = { '亲':'親','爱':'愛','国':'國','剧':'劇','电':'電','视':'視',
    '无':'無','间':'間','侠':'俠','剑':'劍','龙':'龍','凤':'鳳','门':'門','开':'開',
    '关':'關','时':'時','间':'間','乐':'樂','华':'華','东':'東','西':'西','南':'南',
    '风':'風','云':'雲','传':'傳','记':'記','录':'錄','战':'戰','争':'爭','义':'義',
    '气':'氣','万':'萬','与':'與','为':'為','这':'這','个':'個','们':'們','来':'來',
    '过':'過','还':'還','进':'進','远':'遠','运':'運','边':'邊','达':'達','选':'選',
    '双':'雙','对':'對','发':'發','后':'後','里':'裡','面':'面','点':'點','热':'熱' };
  function toTrad(str) {
    return String(str || '').split('').map(function (c) {
      return SIMP_TO_TRAD[c] || c; }).join('');
  }
  function titlesSimilar(a, b) {
    var x = normalizeTitle(toTrad(a)), y = normalizeTitle(toTrad(b));
    if (!x || !y) return false;
    if (x === y) return true;
    if (/^\d+$/.test(x) || /^\d+$/.test(y)) return false;
    /* Positional CJK similarity (simp/trad variants of one title,
       e.g. 男亲女爱/男親女愛 sharing 男/女) needs length >= 4
       (v1.10.1): at length 2, one shared character is already 50%,
       so 千與/千尋 and 我和/我的 counted as "the same title" and
       cleanDisplayTitle truncated 千與千尋 to 千尋 — the card showed
       the wrong name and searching the full title found nothing.
       Short titles still match exactly (爸爸/爸爸 dedupe unchanged). */
    if (x.length === y.length && x.length >= 4 &&
        /[\u3400-\u9fff]/.test(x) && /[\u3400-\u9fff]/.test(y)) {
      var same = 0;
      for (var i = 0; i < x.length; i++) if (x[i] === y[i]) same++;
      if (same / x.length >= 0.5) return true;
    }
    return titleSimilarity(x, y) >= 0.85;
  }
  /* "男亲女爱 男親女愛" -> "男親女愛" (dedupe simp/trad repeats).
     Efficiency (v1.10.28): this pure string->string clean ran
     uncached for every tile (poster placeholder + card name via
     displayTitles), again per row the same entry sits in, three
     times on the detail page, and on every home re-render while
     metadata arrives — probed 2600 tile cleans ~56ms and 2600
     displayTitles ~59ms per home render on desktop for a
     1300-entry library (TV CPU is slower). Memoised by exact
     input string, so results are identical by construction;
     bounded (clear-all at the cap) so a huge library cannot grow
     it without limit, and evicted titles simply recompute. */
  var CLEAN_TITLE_CACHE_MAX = 4096;
  var cleanTitleCache =
    (typeof Map !== 'undefined') ? new Map() : null;
  function cleanDisplayTitleCacheSize() {
    return cleanTitleCache ? cleanTitleCache.size : 0;
  }
  function clearCleanTitleCache() {
    if (cleanTitleCache) cleanTitleCache.clear();
  }
  function cleanDisplayTitle(title) {
    var key = String(title || '');
    if (cleanTitleCache && cleanTitleCache.has(key))
      return cleanTitleCache.get(key);
    var result = cleanDisplayTitleUncached(key);
    if (cleanTitleCache) {
      if (cleanTitleCache.size >= CLEAN_TITLE_CACHE_MAX)
        cleanTitleCache.clear();
      cleanTitleCache.set(key, result);
    }
    return result;
  }
  function cleanDisplayTitleUncached(title) {
    var raw = String(title || '').trim();
    if (/^\d+$/.test(raw)) return raw;  /* 2010 must never become 10 */
    /* duplicated halves with no separator: 男亲女爱男親女愛 */
    if (raw.length >= 4 && raw.length % 2 === 0) {
      var half = raw.length / 2;
      if (titlesSimilar(raw.slice(0, half), raw.slice(half)))
        raw = raw.slice(half);
    }
    var parts = raw.split(/\s+/).filter(Boolean), out = [];
    parts.forEach(function (part) {
      var dup = -1;
      out.forEach(function (o, i) { if (titlesSimilar(o, part)) dup = i; });
      if (dup < 0) out.push(toTrad(part));
      else out[dup] = toTrad(out[dup].length >= part.length ? out[dup] : part);
    });
    return out.join(' ');
  }
  function displayTitles(entry, meta) {
    var metaName = meta && meta.name;
    if (metaName && isWeakTitle(metaName) && !isWeakTitle(entry.title))
      metaName = '';
    var primary = cleanDisplayTitle(metaName || entry.title);
    var candidates = [meta && meta.originalName, entry.title];
    var subtitle = '';
    for (var i = 0; i < candidates.length; i++) {
      var c = candidates[i] && cleanDisplayTitle(candidates[i]);
      if (c && !titlesSimilar(c, primary)) { subtitle = c; break; }
    }
    return { title: primary, subtitle: subtitle };
  }
  /* Persisted meta / cache written by an older build (or a torn
     write) can carry the wrong shape — genres as a bare string,
     origin as a bare code. Coerce instead of throwing: one bad
     cached entry must never blank the home page (v1.10.5). */
  function strArray(v) {
    if (Array.isArray(v)) return v.filter(function (x) {
      return typeof x === 'string' && x; });
    return (typeof v === 'string' && v) ? [v] : [];
  }
  /* Netflix-style category from TMDB genres/origin/language, falling
     back to the folder hint (綜藝/港劇/… folders, year-season variety).
     Returns '' when nothing is known yet (entry stays in 劇集/電影). */
  function classifyEntry(entry, meta) {
    meta = meta || {};
    /* a structurally wrong meta (movie on a series) must not drive
       the category row: ignore it entirely, folder hint decides */
    if (entry && !metaMatchesEntry(entry, meta)) meta = {};
    var genres = strArray(meta.genres).join(' ');
    var ids = Array.isArray(meta.genreIds) ? meta.genreIds : [];
    var origin = strArray(meta.origin);
    var hint = (entry && entry.categoryHint) || '';
    var isSeries = !entry || hasEpisodeStructure(entry);
    var isDoc = ids.indexOf(99) >= 0 || /紀錄|纪录|Documentary/i.test(genres) ||
      hint === '紀錄片';
    var isAnim = ids.indexOf(16) >= 0 ||
      /動畫|动画|動漫|动漫|Animation|Anime/i.test(genres) ||
      hint === '動畫';
    /* variety rows by origin (v1.7.3): only Korean variety had its
       own row, so HK/TW/CN/JP/US/GB variety (probed: genre 10764
       with each origin) all landed in one generic 綜藝節目 row,
       unlike drama/film which split by origin. KR stays first so
       Running Man and KR co-productions never move; origins not
       listed here (e.g. TH) keep the generic row, exactly as before. */
    var VARIETY_ROWS = [['KR', '韓國綜藝'], ['HK', '香港綜藝'],
      ['TW', '台灣綜藝'], ['CN', '內地綜藝'], ['JP', '日本綜藝'],
      ['US', '美國綜藝'], ['GB', '英國綜藝'],
      /* v1.10.11: drama/film already split 26 further origins
         (v1.6.8/v1.10.2) but variety stopped at seven — probed
         TH/FR/AU/SG/NL/MO reality (10764) all landed in generic
         綜藝節目. Appended after GB so existing rows and
         co-production priority never move; unknown origins keep
         the generic row. */
      ['TH', '泰國綜藝'], ['IN', '印度綜藝'], ['FR', '法國綜藝'],
      ['ES', '西班牙綜藝'], ['DE', '德國綜藝'], ['IT', '意大利綜藝'],
      ['AU', '澳洲綜藝'], ['CA', '加拿大綜藝'],
      ['SG', '新加坡綜藝'], ['MY', '馬來西亞綜藝'],
      ['PH', '菲律賓綜藝'], ['ID', '印尼綜藝'], ['VN', '越南綜藝'],
      ['NL', '荷蘭綜藝'], ['SE', '瑞典綜藝'], ['DK', '丹麥綜藝'],
      ['NO', '挪威綜藝'], ['FI', '芬蘭綜藝'], ['TR', '土耳其綜藝'],
      ['RU', '俄羅斯綜藝'], ['PL', '波蘭綜藝'],
      ['MX', '墨西哥綜藝'], ['BR', '巴西綜藝'],
      ['NZ', '紐西蘭綜藝'], ['IE', '愛爾蘭綜藝'],
      ['MO', '澳門綜藝']];
    var isVariety = ids.indexOf(10764) >= 0 || ids.indexOf(10767) >= 0 ||
      /真人秀|脫口秀|脱口秀|綜藝|综艺|Reality|Talk/i.test(genres) ||
      hint === '綜藝' || hint === '綜藝節目' ||
      VARIETY_ROWS.some(function (r) { return hint === r[1]; });
    if (isDoc) return '紀錄片';
    /* Variety before animation: a Japanese anime is 動畫, not 日劇,
       and a Japanese variety show is 日本綜藝, not 綜藝節目. An
       explicit variety folder （台綜/日綜…) is the user's own filing
       and wins; then origin; then unambiguous language only when
       no origin is known yet (search-hit cache) — 'zh'/'en' span
       several rows and stay generic, never guessed. */
    if (isVariety) {
      for (var v = 0; v < VARIETY_ROWS.length; v++)
        if (hint === VARIETY_ROWS[v][1]) return hint;
      /* Korean-language variety was 韓國綜藝 before this split,
         whatever the origin list said: keep that exactly. */
      if (meta.language === 'ko') return '韓國綜藝';
      for (var w = 0; w < VARIETY_ROWS.length; w++)
        if (origin.indexOf(VARIETY_ROWS[w][0]) >= 0)
          return VARIETY_ROWS[w][1];
      if (!origin.length && meta.language === 'ja') return '日本綜藝';
      if (!origin.length &&
          (meta.language === 'cn' || meta.language === 'yue'))
        return '香港綜藝';
      /* v1.10.11: same no-origin language fallback as drama
         (byLanguage below) for the new variety rows — languages
         pointing at one row only; es/pt/en/zh stay generic. */
      if (!origin.length) {
        var varietyByLang = { th: '泰國綜藝', hi: '印度綜藝',
          vi: '越南綜藝', id: '印尼綜藝', ms: '馬來西亞綜藝',
          tl: '菲律賓綜藝', fil: '菲律賓綜藝', nl: '荷蘭綜藝',
          sv: '瑞典綜藝', da: '丹麥綜藝', no: '挪威綜藝',
          nb: '挪威綜藝', nn: '挪威綜藝', fi: '芬蘭綜藝',
          tr: '土耳其綜藝', ru: '俄羅斯綜藝',
          pl: '波蘭綜藝' }[meta.language];
        if (varietyByLang) return varietyByLang;
      }
      return '綜藝節目';
    }
    if (isAnim) return '動畫';
    /* Origin rows are type-aware: a Hong Kong film is 港產片, never
       港劇; a Korean film is 韓國電影, never 韓劇. Folder hints are
       normalised the same way when TMDB has no origin yet. */
    /* v1.6.8: only seven origins had rows, so a Thai/Indian/French/
       Spanish/German/Italian/Australian/Canadian/Singaporean/
       Malaysian/Filipino/Indonesian/Vietnamese title with no genre
       ids fell out of every category row (probed: classifyEntry
       returned '' for all of them), and with genre ids it landed
       in a generic 劇情/恐怖 row instead of its origin row, unlike
       HK/KR/JP titles. Same type-aware rule for the new origins;
       doc/variety/animation above and every old row keep priority. */
    var byOrigin = [
      ['HK', '港劇', '港產片'], ['TW', '台劇', '台灣電影'],
      ['CN', '陸劇', '內地電影'], ['KR', '韓劇', '韓國電影'],
      ['JP', '日劇', '日本電影'], ['US', '美劇', '美國電影'],
      ['GB', '英劇', '英國電影'], ['TH', '泰劇', '泰國電影'],
      ['IN', '印度劇', '印度電影'], ['FR', '法劇', '法國電影'],
      ['ES', '西班牙劇', '西班牙電影'], ['DE', '德劇', '德國電影'],
      ['IT', '意大利劇', '意大利電影'], ['AU', '澳洲劇', '澳洲電影'],
      ['CA', '加拿大劇', '加拿大電影'],
      ['SG', '新加坡劇', '新加坡電影'],
      ['MY', '馬來西亞劇', '馬來西亞電影'],
      ['PH', '菲律賓劇', '菲律賓電影'], ['ID', '印尼劇', '印尼電影'],
      ['VN', '越南劇', '越南電影'],
      /* v1.10.2: probed 32 further origins — every film returned
         '' (no category row at all) and every series fell into a
         generic genre row, unlike the origins above. These 13
         (Nordic, NL/TR/RU/PL, MX/BR, NZ/IE, MO) get the same
         type-aware rows, appended so no existing row moves;
         doc/variety/animation above keep priority. */
      ['NL', '荷蘭劇', '荷蘭電影'],
      ['SE', '瑞典劇', '瑞典電影'],
      ['DK', '丹麥劇', '丹麥電影'],
      ['NO', '挪威劇', '挪威電影'],
      ['FI', '芬蘭劇', '芬蘭電影'],
      ['TR', '土耳其劇', '土耳其電影'],
      ['RU', '俄羅斯劇', '俄羅斯電影'],
      ['PL', '波蘭劇', '波蘭電影'],
      ['MX', '墨西哥劇', '墨西哥電影'],
      ['BR', '巴西劇', '巴西電影'],
      ['NZ', '紐西蘭劇', '紐西蘭電影'],
      ['IE', '愛爾蘭劇', '愛爾蘭電影'],
      ['MO', '澳門劇', '澳門電影']];
    for (var i = 0; i < byOrigin.length; i++) {
      if (origin.indexOf(byOrigin[i][0]) >= 0)
        return isSeries ? byOrigin[i][1] : byOrigin[i][2];
    }
    if (meta.language === 'ko') return isSeries ? '韓劇' : '韓國電影';
    if (meta.language === 'ja') return isSeries ? '日劇' : '日本電影';
    var hintPair = { '港劇': ['港劇', '港產片'], '港產片': ['港劇', '港產片'],
      '台劇': ['台劇', '台灣電影'], '台灣電影': ['台劇', '台灣電影'],
      '陸劇': ['陸劇', '內地電影'], '內地電影': ['陸劇', '內地電影'],
      '韓劇': ['韓劇', '韓國電影'], '韓國電影': ['韓劇', '韓國電影'],
      '日劇': ['日劇', '日本電影'], '日本電影': ['日劇', '日本電影'],
      '美劇': ['美劇', '美國電影'], '美國電影': ['美劇', '美國電影'],
      '英劇': ['英劇', '英國電影'], '英國電影': ['英劇', '英國電影'],
      '泰劇': ['泰劇', '泰國電影'], '泰國電影': ['泰劇', '泰國電影'],
      '印度劇': ['印度劇', '印度電影'],
      '印度電影': ['印度劇', '印度電影'],
      '法劇': ['法劇', '法國電影'], '法國電影': ['法劇', '法國電影'],
      '西班牙劇': ['西班牙劇', '西班牙電影'],
      '西班牙電影': ['西班牙劇', '西班牙電影'],
      '德劇': ['德劇', '德國電影'], '德國電影': ['德劇', '德國電影'],
      '意大利劇': ['意大利劇', '意大利電影'],
      '意大利電影': ['意大利劇', '意大利電影'],
      '澳洲劇': ['澳洲劇', '澳洲電影'],
      '澳洲電影': ['澳洲劇', '澳洲電影'],
      '加拿大劇': ['加拿大劇', '加拿大電影'],
      '加拿大電影': ['加拿大劇', '加拿大電影'],
      '新加坡劇': ['新加坡劇', '新加坡電影'],
      '新加坡電影': ['新加坡劇', '新加坡電影'],
      '馬來西亞劇': ['馬來西亞劇', '馬來西亞電影'],
      '馬來西亞電影': ['馬來西亞劇', '馬來西亞電影'],
      '菲律賓劇': ['菲律賓劇', '菲律賓電影'],
      '菲律賓電影': ['菲律賓劇', '菲律賓電影'],
      '印尼劇': ['印尼劇', '印尼電影'],
      '印尼電影': ['印尼劇', '印尼電影'],
      '越南劇': ['越南劇', '越南電影'],
      '越南電影': ['越南劇', '越南電影'],
      '荷蘭劇': ['荷蘭劇', '荷蘭電影'],
      '荷蘭電影': ['荷蘭劇', '荷蘭電影'],
      '瑞典劇': ['瑞典劇', '瑞典電影'],
      '瑞典電影': ['瑞典劇', '瑞典電影'],
      '丹麥劇': ['丹麥劇', '丹麥電影'],
      '丹麥電影': ['丹麥劇', '丹麥電影'],
      '挪威劇': ['挪威劇', '挪威電影'],
      '挪威電影': ['挪威劇', '挪威電影'],
      '芬蘭劇': ['芬蘭劇', '芬蘭電影'],
      '芬蘭電影': ['芬蘭劇', '芬蘭電影'],
      '土耳其劇': ['土耳其劇', '土耳其電影'],
      '土耳其電影': ['土耳其劇', '土耳其電影'],
      '俄羅斯劇': ['俄羅斯劇', '俄羅斯電影'],
      '俄羅斯電影': ['俄羅斯劇', '俄羅斯電影'],
      '波蘭劇': ['波蘭劇', '波蘭電影'],
      '波蘭電影': ['波蘭劇', '波蘭電影'],
      '墨西哥劇': ['墨西哥劇', '墨西哥電影'],
      '墨西哥電影': ['墨西哥劇', '墨西哥電影'],
      '巴西劇': ['巴西劇', '巴西電影'],
      '巴西電影': ['巴西劇', '巴西電影'],
      '紐西蘭劇': ['紐西蘭劇', '紐西蘭電影'],
      '紐西蘭電影': ['紐西蘭劇', '紐西蘭電影'],
      '愛爾蘭劇': ['愛爾蘭劇', '愛爾蘭電影'],
      '愛爾蘭電影': ['愛爾蘭劇', '愛爾蘭電影'],
      '澳門劇': ['澳門劇', '澳門電影'],
      '澳門電影': ['澳門劇', '澳門電影'] }[hint];
    if (hintPair) return isSeries ? hintPair[0] : hintPair[1];
    /* TMDB codes Cantonese original_language as 'cn' (some sources
       'yue'): with no origin country (e.g. detail fetch failed and
       only the search hit is cached) a Cantonese title is still
       港劇/港產片, not unclassified. 'zh'/'en' stay unassigned —
       Mandarin/English span several of the origin rows. */
    if (meta.language === 'cn' || meta.language === 'yue')
      return isSeries ? '港劇' : '港產片';
    /* Same no-origin fallback for languages that point at one new
       origin row (v1.6.8): Thai/Hindi/Vietnamese/Indonesian/Malay/
       Tagalog search hits classify even before the detail fetch
       supplies origin_country. fr/es/de/it stay unassigned here —
       they span several countries, so only a real origin or folder
       hint may claim those rows, never a language guess. */
    var byLanguage = { th: ['泰劇', '泰國電影'],
      hi: ['印度劇', '印度電影'], vi: ['越南劇', '越南電影'],
      id: ['印尼劇', '印尼電影'], ms: ['馬來西亞劇', '馬來西亞電影'],
      tl: ['菲律賓劇', '菲律賓電影'],
      fil: ['菲律賓劇', '菲律賓電影'],
      /* v1.10.2: same for the new origins whose language points
         at one row (Dutch/Swedish/Danish/Norwegian/Finnish/
         Turkish/Russian/Polish). es/pt/en stay unassigned —
         they span several rows, never guessed. */
      nl: ['荷蘭劇', '荷蘭電影'],
      sv: ['瑞典劇', '瑞典電影'],
      da: ['丹麥劇', '丹麥電影'],
      no: ['挪威劇', '挪威電影'],
      nb: ['挪威劇', '挪威電影'],
      nn: ['挪威劇', '挪威電影'],
      fi: ['芬蘭劇', '芬蘭電影'],
      tr: ['土耳其劇', '土耳其電影'],
      ru: ['俄羅斯劇', '俄羅斯電影'],
      pl: ['波蘭劇', '波蘭電影'] }[meta.language];
    if (byLanguage) return isSeries ? byLanguage[0] : byLanguage[1];
    /* Genre rows (v1.6.4): only 喜劇/動作 existed, so a horror /
       thriller / romance / sci-fi title with no listed origin (search
       -hit cache carries genre_ids but no origin_country) fell out
       of every category row while a
       comedy/action title got one. An explicit genre folder hint
       wins inside this block (user filed it there on purpose);
       otherwise 喜劇/動作 keep their old priority so no title that
       already had a row moves, and the new genres only claim titles
       that were previously unclassified. Origin/language rows above
       still win, exactly as before. */
    var GENRE_ROWS = [
      ['喜劇', [35], /喜劇|喜剧|Comedy/i],
      ['動作', [28, 10759], /動作|动作|Action/i],
      ['恐怖', [27], /恐怖|Horror/i],
      ['懸疑', [53, 9648], /懸疑|悬疑|驚悚|惊悚|Thriller|Mystery/i],
      ['科幻', [878, 10765], /科幻|Science[- ]Fiction|Sci-?Fi/i],
      ['愛情', [10749], /愛情|爱情|Romance/i],
      ['犯罪', [80], /犯罪|Crime/i],
      ['奇幻', [14], /奇幻|Fantasy/i],
      ['冒險', [12], /冒險|冒险|Adventure/i],
      ['家庭', [10751], /家庭|Family/i],
      ['兒童', [10762], /兒童|儿童|Kids|Children/i],
      ['戰爭', [10752, 10768], /戰爭|战争|\bWar\b/i],
      ['歷史', [36], /歷史|历史|History/i],
      ['劇情', [18, 10766], /劇情|剧情|肥皂劇|肥皂剧|Drama|\bSoap\b/i],
      /* last TMDB genre ids (v1.7.8): probed every movie/TV genre
         id — 10402 Music, 37 Western, 10763 News and 10770 TV
         Movie were the only ones returning '' (no row at all),
         and TVMaze 'Music' / iTunes 'Musicals'/'Western' names
         likewise. Appended after 劇情 so they only claim titles
         that were previously unclassified; no existing row moves.
         A concert film also tagged Documentary stays 紀錄片. */
      ['音樂', [10402], /音樂|音乐|Music|Musical/i],
      ['西部', [37], /西部|Western/i],
      ['新聞', [10763], /新聞|新闻|\bNews\b/i],
      ['電視電影', [10770], /電視電影|电视电影|TV Movie/i],
      /* name-only genres (v1.8.7): TMDB ids were all covered in
         v1.7.8, but TVMaze/iTunes meta carries genre NAMES only
         (no ids, no origin — parseTvMaze/parseItunes), and Sports/
         Food/Travel/Nature/Supernatural/Medical/Legal/Espionage/
         DIY all returned '' (probed every TVMaze genre name), so
         a sports/food/travel show with no TMDB key fell out of
         every category row. Appended after 電視電影 so they only
         claim titles that were previously unclassified; an explicit
         folder hint still wins inside this block, and origin/
         doc/variety/animation above keep priority. */
      ['體育', [], /體育|体育|運動|运动|\bSports?\b/i],
      ['美食', [], /美食|烹飪|烹饪|\bFood\b|Cooking/i],
      ['旅遊', [], /旅遊|旅游|旅行|\bTravel\b/i],
      ['自然', [], /自然|野生|\bNature\b|Wildlife/i],
      ['超自然', [], /超自然|Supernatural/i],
      ['醫療', [], /醫療|医疗|Medical/i],
      ['法律', [], /法律|律政|Legal/i],
      ['間諜', [], /間諜|间谍|Espionage|\bSpy\b/i],
      ['家居', [], /家居|裝修|装修|DIY|Home Improvement/i]];
    for (var g = 0; g < GENRE_ROWS.length; g++)
      if (hint === GENRE_ROWS[g][0]) return hint;
    for (var h = 0; h < GENRE_ROWS.length; h++) {
      var row = GENRE_ROWS[h];
      for (var k = 0; k < row[1].length; k++)
        if (ids.indexOf(row[1][k]) >= 0) return row[0];
      if (row[2].test(genres)) return row[0];
    }
    return hint && hint !== '電影' && hint !== '綜藝' ? hint : '';
  }
  /* Home category rows: known Netflix-style order first, then any
     other category that actually has titles (dynamic — a new folder
     hint or genre must never silently vanish from the home page),
     biggest first. */
  var CATEGORY_ORDER = ['韓國綜藝',
    /* v1.7.3 variety rows: only shown when the library has titles;
       the generic 綜藝節目 row keeps its old place below */
    '香港綜藝', '台灣綜藝', '內地綜藝', '日本綜藝', '美國綜藝',
    '英國綜藝',
    /* v1.10.11 variety rows: only shown when titles exist */
    '泰國綜藝', '印度綜藝', '法國綜藝', '西班牙綜藝', '德國綜藝',
    '意大利綜藝', '澳洲綜藝', '加拿大綜藝', '新加坡綜藝',
    '馬來西亞綜藝', '菲律賓綜藝', '印尼綜藝', '越南綜藝',
    '荷蘭綜藝', '瑞典綜藝', '丹麥綜藝', '挪威綜藝', '芬蘭綜藝',
    '土耳其綜藝', '俄羅斯綜藝', '波蘭綜藝', '墨西哥綜藝',
    '巴西綜藝', '紐西蘭綜藝', '愛爾蘭綜藝', '澳門綜藝',
    '港劇', '港產片', '韓劇', '韓國電影',
    '日劇', '日本電影', '台劇', '台灣電影', '陸劇', '內地電影',
    '美劇', '美國電影', '英劇', '英國電影',
    /* v1.6.8 origin rows: only shown when the library has titles */
    '泰劇', '泰國電影', '印度劇', '印度電影', '法劇', '法國電影',
    '西班牙劇', '西班牙電影', '德劇', '德國電影',
    '意大利劇', '意大利電影', '澳洲劇', '澳洲電影',
    '加拿大劇', '加拿大電影', '新加坡劇', '新加坡電影',
    '馬來西亞劇', '馬來西亞電影', '菲律賓劇', '菲律賓電影',
    '印尼劇', '印尼電影', '越南劇', '越南電影',
    /* v1.10.2 origin rows: only shown when the library has titles */
    '荷蘭劇', '荷蘭電影',
    '瑞典劇', '瑞典電影',
    '丹麥劇', '丹麥電影',
    '挪威劇', '挪威電影',
    '芬蘭劇', '芬蘭電影',
    '土耳其劇', '土耳其電影',
    '俄羅斯劇', '俄羅斯電影',
    '波蘭劇', '波蘭電影',
    '墨西哥劇', '墨西哥電影',
    '巴西劇', '巴西電影',
    '紐西蘭劇', '紐西蘭電影',
    '愛爾蘭劇', '愛爾蘭電影',
    '澳門劇', '澳門電影',
    '紀錄片', '綜藝節目',
    '動畫', '喜劇', '動作', '恐怖', '懸疑', '科幻', '愛情', '犯罪',
    '奇幻', '冒險', '家庭', '兒童', '戰爭', '歷史', '劇情',
    /* v1.7.8 last genre rows: only shown when titles exist */
    '音樂', '西部', '新聞', '電視電影',
    /* v1.8.7 name-only genre rows: only shown when titles exist */
    '體育', '美食', '旅遊', '自然', '超自然', '醫療', '法律',
    '間諜', '家居'];
  function categoryRows(byCat) {
    byCat = byCat || {};
    var rows = [], seen = {};
    CATEGORY_ORDER.forEach(function (c) {
      if (byCat[c] && byCat[c].length) {
        rows.push({ title: c, kind: 'entry', items: byCat[c] });
        seen[c] = 1;
      }
    });
    Object.keys(byCat).filter(function (c) {
      return !seen[c] && byCat[c] && byCat[c].length;
    }).sort(function (a, b) {
      return byCat[b].length - byCat[a].length || (a < b ? -1 : 1);
    }).forEach(function (c) {
      rows.push({ title: c, kind: 'entry', items: byCat[c] });
    });
    return rows;
  }
  /* 最近更新 row (v1.8.4): every home row was alphabetical
     (category/劇集/電影 all sort by title), so a title just added
     to OneDrive was buried wherever its name falls — probed: the
     newest of 32 titles sat at position 31. groupLibrary already
     tracks each entry's latest file time (latestAt, max
     lastModifiedDateTime, so a series jumps up when a new episode
     lands); nothing on the home page used it. Newest first,
     title order breaks ties, capped like 繼續睇. Entries with no
     timestamp (0/NaN/missing) never enter the row, so a library
     without dates renders exactly as before. Input order is not
     mutated (filter copies before sorting). */
  var RECENT_ROW_MAX = 20;
  function recentEntries(all, limit) {
    var cap = limit > 0 ? Math.floor(limit) : RECENT_ROW_MAX;
    var seen = {}, out = [];
    (all || []).filter(function (e) {
      return e && isFinite(e.latestAt) && e.latestAt > 0;
    }).sort(function (a, b) {
      return (b.latestAt - a.latestAt) ||
        titleCompare(a.title || '', b.title || '');
    }).forEach(function (e) {
      if (out.length >= cap) return;
      if (e.key) {
        if (seen[e.key]) return;
        seen[e.key] = 1;
      }
      out.push(e);
    });
    return out;
  }
  var META_CACHE_V = 6;  /* v6: purge wrong-kind matches (Running Man film) */
  function metaCacheKey(entryKey, hasTmdbKey) {
    return 'v' + META_CACHE_V + '|' + (hasTmdbKey ? 'tmdb' : 'notmdb') +
      '|' + entryKey;
  }
  /* Transient metadata failure vs genuine miss (v1.9.3, stability):
     every metadata fetch swallows its error into null (offline,
     timeout, TMDB 429/5xx all look like "no match"), and pumpMeta
     cached that null as notFound with no expiry — probed:
     shouldRefetchMeta on a year-old notFound still returned false,
     so one launch on flaky Wi-Fi (or one throttled minute) left a
     title posterless forever, and its category row never arrived.
     Now a miss is only cached when every source actually answered
     (health.transient stays unset); a transient miss retries next
     launch / next queueMeta. A genuine miss expires after a week
     so titles added to TMDB later still get found, and a miss with
     no/invalid timestamp refetches once and restamps. 401/403/404
     are answers, not transients: a bad key must not re-hammer
     every source on every launch. */
  var META_NOT_FOUND_TTL_MS = 7 * 24 * 60 * 60 * 1000;
  function isTransientMetaStatus(status) {
    return status === 0 || status === 408 || status === 429 ||
      status >= 500;
  }
  function metaNotFoundExpired(cached, now) {
    if (!cached || !cached.notFound) return false;
    if (!isFinite(cached.at) || cached.at <= 0) return true;
    return (now || Date.now()) - cached.at >= META_NOT_FOUND_TTL_MS;
  }
  function metaMissCacheable(health) {
    return !(health && health.transient);
  }
  function shouldRefetchMeta(cached, hasTmdbKey, entry, now) {
    if (!cached) return true;
    if (cached.cacheV !== META_CACHE_V) return true;
    if (metaNotFoundExpired(cached, now)) return true;
    if (entry && !metaMatchesEntry(entry, cached)) return true;
    if (hasTmdbKey && cached.source !== 'tmdb' && !cached.tmdbTried)
      return true;
    return false;
  }

  /* TMDB key from a OneDrive text file (typing a key on TV is painful):
     accept a bare v3 key (32 hex) or v4 read token (JWT), possibly with
     a label like "API Key: xxx", quotes, whitespace/newlines around it. */
  function extractTmdbKey(text) {
    var t = String(text || '');
    var jwt = /eyJ[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}/.exec(t);
    if (jwt) return jwt[0];
    var hex = /(?:^|[^0-9a-fA-F])([0-9a-fA-F]{32})(?![0-9a-fA-F])/.exec(t);
    if (hex) return hex[1].toLowerCase();
    return '';
  }
  function isTmdbKeyFileName(name) {
    var n = String(name || '').trim().toLowerCase();
    return n === 'tmdb-key.txt' || n === 'tmdb.txt' ||
      n === 'tmdb-key.txt.txt' || n === 'tmdb.txt.txt';
  }
  /* Auto-import only when no key stored, or the file changed since the
     last import. A first-seen file must not override a manually typed
     key; an unchanged file must not undo a manual edit/clear. */
  function shouldImportKeyFile(storedKey, stamp, lastStamp) {
    if (!stamp) return false;
    if (!storedKey) return true;  /* keep retrying until a key is saved */
    if (stamp === lastStamp) return false;
    return !!lastStamp;   /* file changed since a previous import */
  }

  /* Recursive folder traversal for the library scan. Graph search proved
     unreliable on a real account (returned nothing while folder listing
     showed the file), so the scan walks children listings BFS from root.
     fetchChildren(folderId|null) -> Promise<items[]> (already paged).
     Annotates each collected item with its parent folder path/name so
     filename parsing keeps the folder signal.

     v1.6.2 efficiency: folders are listed with bounded concurrency
     (default 4) instead of strictly one at a time. The old serial walk
     paid one full Graph round-trip per folder, so a library spread over
     many season folders scanned linearly slower the more folders it had;
     the first (blocking) scan and every manual rescan felt that in full.
     4 in flight keeps well clear of Graph throttling (graphGet already
     retries 429/5xx with Retry-After) while cutting wall-clock scan time
     roughly by the concurrency factor on folder-heavy libraries.
     Semantics preserved: maxDepth/maxFolders/maxVideos caps, per-folder
     failure tolerance (only a root failure with nothing collected
     rejects), key-file preference, parent annotation. Folders are also
     deduped at enqueue time (a folder listed twice, or a cycle back to
     an already-queued folder, is fetched once), and the collected
     videos/subtitles are sorted by parent path + name at the end so the
     result order is deterministic even though folders finish out of
     order. */
  var SCAN_CONCURRENCY = 4;
  function traverseDrive(fetchChildren, opts, onProgress) {
    opts = opts || {};
    var maxDepth = opts.maxDepth != null ? opts.maxDepth : 8;
    var maxFolders = opts.maxFolders != null ? opts.maxFolders : 500;
    var maxVideos = opts.maxVideos != null ? opts.maxVideos : 2000;
    var concurrency = opts.concurrency != null
      ? Math.max(1, Math.floor(opts.concurrency) || 1)
      : SCAN_CONCURRENCY;
    var videos = [], subs = [], seenItems = {}, seenFolders = {},
        queuedFolders = {}, keyFile = null;
    var scannedFolders = 0, startedFolders = 0, inflight = 0,
        failures = 0, nextSeq = 0, settled = false;
    var queue = [{ id: null, name: 'OneDrive', path: '', depth: 0, seq: 0 }];
    queuedFolders.__root__ = 1;
    function progress() {
      if (onProgress) onProgress({ folders: scannedFolders,
        videos: videos.length, queued: queue.length + inflight });
    }
    function byPathThenName(a, b) {
      var pa = a._parentPath || '', pb = b._parentPath || '';
      if (pa !== pb) return pa < pb ? -1 : 1;
      var na = a.name || '', nb = b.name || '';
      return na < nb ? -1 : (na > nb ? 1 : 0);
    }
    return new Promise(function (resolve, reject) {
      function finish() {
        if (settled) return;
        settled = true;
        videos.sort(byPathThenName);
        subs.sort(byPathThenName);
        resolve({ videos: videos, subtitles: subs, keyFile: keyFile,
          folders: scannedFolders, failures: failures });
      }
      function collect(cur, items) {
        (items || []).forEach(function (it) {
          if (!it || !it.id) return;
          if (it.folder) {
            if (cur.depth < maxDepth && !seenFolders[it.id] &&
                !queuedFolders[it.id]) {
              queuedFolders[it.id] = 1;
              queue.push({ id: it.id, name: it.name || '',
                path: cur.path + '/' + (it.name || ''),
                depth: cur.depth + 1, seq: ++nextSeq });
            }
            return;
          }
          if (it.file && isTmdbKeyFileName(it.name)) {
            var score = (cur.depth === 0 ? 2 : 0) +
              (it.name.toLowerCase() === 'tmdb-key.txt' ? 1 : 0);
            /* equal score: the folder queued first (BFS order) wins,
               not whichever listing happened to finish first */
            if (!keyFile || score > (keyFile._keyScore || 0) ||
                (score === (keyFile._keyScore || 0) &&
                 cur.seq < (keyFile._keySeq || 0))) {
              it._keyScore = score; it._keySeq = cur.seq; keyFile = it;
            }
            return;
          }
          if (seenItems[it.id]) return;
          var isV = isVideo(it), isS = !isV && isSubtitle(it);
          if (!isV && !isS) return;
          if (isV && videos.length >= maxVideos) return;
          seenItems[it.id] = 1;
          it._parentPath = cur.path;
          it._parentName = cur.name;
          var pr = it.parentReference || {};
          it.parentReference = { id: pr.id || cur.id || undefined,
            name: cur.name,
            path: '/drive/root:' + cur.path };
          if (isV) videos.push(it); else subs.push(it);
        });
      }
      function pump() {
        if (settled) return;
        while (inflight < concurrency && queue.length &&
               startedFolders < maxFolders &&
               videos.length < maxVideos) {
          var cur = queue.shift();
          var key = cur.id || '__root__';
          delete queuedFolders[key];
          if (seenFolders[key]) continue;
          seenFolders[key] = 1;
          startedFolders++;
          inflight++;
          (function (cur) {
            var p;
            try { p = fetchChildren(cur.id); }
            catch (e) { p = Promise.reject(e); }
            Promise.resolve(p).then(function (items) {
              inflight--;
              scannedFolders++;
              collect(cur, items);
              progress();
              pump();
            }, function (e) {
              inflight--;
              failures++;
              scannedFolders++;
              progress();
              if (!cur.id && !videos.length && !queue.length &&
                  !inflight) {
                if (!settled) { settled = true; reject(e); }
                return;
              }
              pump();
            });
          })(cur);
        }
        if (!inflight && (!queue.length ||
            startedFolders >= maxFolders ||
            videos.length >= maxVideos)) finish();
      }
      pump();
    });
  }

  /* --- library cache + Graph delta merge (pure, tested) --- */
  function compactItem(it) {
    if (!it) return null;
    var t = thumbUrl(it);
    return { id: it.id, name: it.name, size: it.size || 0,
      lastModifiedDateTime: it.lastModifiedDateTime || '',
      file: it.file || {}, eTag: it.eTag || '',
      video: it.video ? { duration: it.video.duration || 0,
        fourCC: it.video.fourCC || '', audioFormat: it.video.audioFormat || '',
        width: it.video.width || 0, height: it.video.height || 0,
        bitrate: it.video.bitrate || 0 } : undefined,
      thumbnails: t ? [{ large: { url: t } }] : [],
      _parentPath: it._parentPath || '',
      _parentName: it._parentName || '',
      _accountId: it._accountId || '',
      _accountName: it._accountName || '',
      parentReference: it.parentReference || {} };
  }
  function annotateParent(it) {
    var segs = parentSegments(it.parentReference &&
      it.parentReference.path);
    it._parentPath = segs.length ? '/' + segs.join('/') : '';
    it._parentName = segs.length ? segs[segs.length - 1] : 'OneDrive';
    if (!it.parentReference) it.parentReference = {};
    it.parentReference.path = '/drive/root:' + it._parentPath;
    it.parentReference.name = it._parentName;
    return it;
  }
  /* Merge Graph delta items into cached {videos, subtitles, keyFile}.
     Handles additions, renames/moves (same id, new name/path) and
     deletions (deleted facet). Folder items are ignored except that a
     renamed folder's children arrive as their own delta entries. */
  /* Fingerprint of everything the library/UI reads from an item, so
     mergeDelta can tell a real change from Graph re-reporting an
     identical item. Account tags are excluded (delta items arrive
     untagged); file hashes / downloadUrl are excluded because
     compactItem already drops them from the cache, so keeping the
     old item loses nothing. parentReference.id stays in: it drives
     the sidecar-folder fallback, and a false "changed" only costs
     the fast path, never correctness. */
  function itemFingerprint(it) {
    var c = compactItem(it);
    if (!c) return '';
    c._accountId = ''; c._accountName = '';
    c.file = { mimeType: (c.file && c.file.mimeType) || '' };
    c.parentReference = {
      id: (c.parentReference && c.parentReference.id) || '',
      path: '/drive/root:' + (c._parentPath || '') };
    return JSON.stringify(c);
  }
  function mergeDelta(cached, deltaItems) {
    var videos = {}, subs = {}, keyFile = cached.keyFile || null;
    (cached.videos || []).forEach(function (v) { videos[v.id] = v; });
    (cached.subtitles || []).forEach(function (v) { subs[v.id] = v; });
    var changed = 0;
    (deltaItems || []).forEach(function (it) {
      if (!it || !it.id) return;
      if (it.deleted) {
        if (videos[it.id] || subs[it.id]) changed++;
        delete videos[it.id]; delete subs[it.id];
        if (keyFile && keyFile.id === it.id) { keyFile = null; changed++; }
        return;
      }
      if (it.folder || !it.file) return;
      var item = annotateParent(compactItem(it));
      if (isTmdbKeyFileName(it.name)) {
        if (!keyFile || keyFile.id === it.id ||
            it.name.toLowerCase() === 'tmdb-key.txt') {
          if (!keyFile ||
              itemFingerprint(keyFile) !== itemFingerprint(item))
            changed++;
          keyFile = item;
        }
        return;
      }
      /* v1.8.2: changed must cover EVERY difference (move to another
         folder with the same name, same-name replacement, subtitle
         add/edit, type flip) — before, only new/renamed videos
         counted, so the count could not be trusted to skip work. */
      if (isVideo(it)) {
        if (!videos[it.id] || subs[it.id] ||
            itemFingerprint(videos[it.id]) !== itemFingerprint(item))
          changed++;
        videos[it.id] = item; delete subs[it.id];
      } else if (isSubtitle(it)) {
        if (!subs[it.id] || videos[it.id] ||
            itemFingerprint(subs[it.id]) !== itemFingerprint(item))
          changed++;
        subs[it.id] = item; delete videos[it.id];
      } else if (videos[it.id] || subs[it.id]) {
        delete videos[it.id]; delete subs[it.id]; changed++;
      }
    });
    return { videos: Object.keys(videos).map(function (k) { return videos[k]; }),
      subtitles: Object.keys(subs).map(function (k) { return subs[k]; }),
      keyFile: keyFile, changed: changed };
  }

  /* Library-cache sanitiser (v1.10.5, stability): loadLibraryCache
     used to check only that videos was an array, so one torn /
     old-shape entry (null, a bare string, subtitles stored as a
     string, a numeric deltaLink) threw inside scanAndShowHome /
     applyLibrary and the app opened blank with no way back except
     clearing storage. Now only well-formed items survive (object
     with a usable id + string name); the rest of the cached
     library still opens instantly and the background delta/full
     scan repairs whatever was dropped. Returns null when there is
     no usable cache at all, exactly like a missing cache. */
  /* Cache format v3 (v1.10.38): v2 caches were built when
     disguised-extension / facet-only videos were dropped at
     scan time, and a no-change delta will never re-report those
     unchanged files — without this, Adams's .m11111kv would
     stay invisible until a manual rescan. An old cache still
     renders instantly; it just forces ONE background full scan
     (login/resume/watchlist/meta live under separate keys and
     are untouched), which then saves as v3. */
  var LIBRARY_CACHE_VERSION = 3;
  function cacheNeedsRescan(cache) {
    return !!(cache && (cache.v || 0) < LIBRARY_CACHE_VERSION);
  }
  function isCacheItem(it) {
    return !!(it && typeof it === 'object' && !Array.isArray(it) &&
      (typeof it.id === 'string' ? it.id !== ''
        : typeof it.id === 'number' && isFinite(it.id)) &&
      typeof it.name === 'string' && it.name !== '');
  }
  function sanitizeLibraryCache(data) {
    if (!data || typeof data !== 'object' || Array.isArray(data) ||
        !Array.isArray(data.videos)) return null;
    return { v: data.v, at: data.at || 0,
      deltaLink: typeof data.deltaLink === 'string' ? data.deltaLink : '',
      videos: data.videos.filter(isCacheItem),
      subtitles: Array.isArray(data.subtitles)
        ? data.subtitles.filter(isCacheItem) : [],
      keyFile: isCacheItem(data.keyFile) ? data.keyFile : null };
  }
  /* The fresh deltaLink from a no-change delta (or the token after
     a full scan) is persisted under its own tiny key instead of
     rewriting the whole library cache just to store it (v1.8.2).
     It lives under libraryPrefix, so storageDump already skips it
     and account removal clears it alongside the cache. */
  function libraryDeltaKey(acctId) {
    return LS.libraryPrefix + acctId + '.delta';
  }

  /* Player OSD title: localized show/movie title + episode, never the
     raw filename. ctx: {title, type, season, episode, episodeLabel,
     episodeName, year} */
  function formatPlayerTitle(ctx) {
    ctx = ctx || {};
    var title = cleanDisplayTitle(ctx.title || '') || '影片';
    if (ctx.episode != null) {
      var dateLabel = ctx.airDate ||
        (ctx.episodeLabel && /^\d{4}-/.test(ctx.episodeLabel)
          ? ctx.episodeLabel : '');
      var ep;
      if (isYearSeason(ctx.season))
        ep = ctx.season + '年 第' + ctx.episode + '集' +
             (dateLabel ? ' · ' + dateLabel : '');
      else if (ctx.episodeLabel && !dateLabel) ep = ctx.episodeLabel;
      else if (ctx.season === 0) ep = '特別篇 第' + ctx.episode + '集';
      else if (dateLabel && ctx.episode > 9999) ep = dateLabel;
      else ep = '第' + (ctx.season || 1) + '季 第' + ctx.episode + '集' +
                (dateLabel ? ' · ' + dateLabel : '');
      return title + ' · ' + ep +
        (ctx.episodeName ? ' ' + ctx.episodeName : '');
    }
    return title + (ctx.year ? '（' + ctx.year + '）' : '');
  }

  /* --- multi-account (pure, tested) ---
     Each account: {id, name, refresh}. Items carry _accountId/_accountName
     so merged library/search/continue rows know their source and playback
     refreshes the downloadUrl with that account's own token. */
  function itemUid(item) {
    return item ? ((item._accountId || '') + '|' + item.id) : '';
  }
  function tagAccountItems(items, acct) {
    var list = Array.isArray(items) ? items.filter(function (it) {
      return it && typeof it === 'object';
    }) : [];
    list.forEach(function (it) {
      if (acct) { it._accountId = acct.id; it._accountName = acct.name || ''; }
    });
    return list;
  }
  function accountIdFor(name, existing) {
    var base = String(name || '').toLowerCase()
      .replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '') || 'account';
    var id = base, n = 2, taken = {};
    (existing || []).forEach(function (a) { taken[a.id] = 1; });
    while (taken[id]) id = base + '-' + (n++);
    return id;
  }
  /* Re-login of the same account replaces its refresh token in place
     (keeps id, so its library cache/delta survive); a new account appends. */
  function upsertAccount(list, acct) {
    var out = (list || []).slice(), found = -1;
    out.forEach(function (a, i) {
      if (found < 0 && ((acct.id && a.id === acct.id) ||
          (acct.name && a.name &&
           a.name.toLowerCase() === acct.name.toLowerCase()))) found = i;
    });
    if (found >= 0) {
      out[found] = { id: out[found].id, name: acct.name || out[found].name,
                     refresh: acct.refresh || out[found].refresh };
    } else {
      out.push({ id: acct.id || accountIdFor(acct.name, out),
                 name: acct.name || '', refresh: acct.refresh || '' });
    }
    return out;
  }
  function removeAccount(list, id) {
    return (list || []).filter(function (a) { return a.id !== id; });
  }
  /* Pre-multi-account installs: one refresh token + account name. */
  function migrateLegacyAccount(legacy) {
    if (!legacy || !legacy.refresh) return [];
    return [{ id: 'a1', name: legacy.account || '帳戶 1',
              refresh: legacy.refresh }];
  }
  /* --- account recovery across every storage format we ever wrote ---
     v1.4.0 migration bug (real TV, 2026-12-29): legacy keys were
     deleted before the new odtv.accounts value was ever persisted,
     so the next launch demanded login again. Recovery therefore:
     scan ALL plausible old keys, merge (never drop a token), persist
     the new format, read it back and verify, and only then may the
     caller delete legacy keys. Diagnostics carry counts only —
     never a token, code or account name. */
  function accountFromObject(o) {
    if (!o || typeof o !== 'object') return null;
    var refresh = o.refresh || o.refreshToken || o.refresh_token ||
      (o.token && (o.token.refresh_token || o.token.refreshToken)) || '';
    if (!refresh || typeof refresh !== 'string') return null;
    return { id: o.id || '', name: o.name || o.account ||
      o.userPrincipalName || o.displayName || o.email ||
      o.username || '', refresh: refresh };
  }
  function parseStoredAccounts(raw) {
    if (!raw) return [];
    var data = raw;
    if (typeof raw === 'string') {
      try { data = JSON.parse(raw); } catch (e) { return []; }
      if (typeof data === 'string') {   /* double-encoded */
        try { data = JSON.parse(data); } catch (e) { return []; }
      }
    }
    var list = Array.isArray(data) ? data
      : (data && Array.isArray(data.accounts) ? data.accounts : [data]);
    return list.map(accountFromObject).filter(Boolean);
  }
  function isLegacyAccountKey(key) {
    if (!key || key === 'odtv.accounts') return false;
    if (!/odtv|onedrive/i.test(key)) return false;
    if (/tmdb|client|resume|meta|library|intro/i.test(key)) return false;
    return /refresh|account|token|auth|login|user/i.test(key);
  }
  /* dump: plain {localStorageKey: stringValue}. Returns merged
     accounts from the new format AND every legacy format found. */
  function recoverAccountsFromDump(dump) {
    dump = dump || {};
    var found = parseStoredAccounts(dump['odtv.accounts']);
    var legacyName = dump['odtv.account'] || dump['odtv.accountName'] ||
      dump['onedrive.account'] || '';
    Object.keys(dump).forEach(function (key) {
      if (!isLegacyAccountKey(key)) return;
      var val = dump[key];
      if (!val || typeof val !== 'string') return;
      var parsed = parseStoredAccounts(val);
      if (parsed.length) { found = found.concat(parsed); return; }
      /* bare token string under a refresh-ish key (not JSON, not a
         name): long opaque value, no spaces */
      if (/refresh/i.test(key) && val.length >= 20 && !/\s/.test(val) &&
          val[0] !== '{' && val[0] !== '[')
        found.push({ id: '', name: legacyName, refresh: val });
    });
    return mergeRecoveredAccounts(found);
  }
  function mergeRecoveredAccounts(list) {
    var out = [], seenRefresh = {};
    (list || []).forEach(function (a) {
      if (!a || !a.refresh || seenRefresh[a.refresh]) return;
      seenRefresh[a.refresh] = 1;
      out.push({ id: a.id || '', name: a.name || '', refresh: a.refresh });
    });
    out.forEach(function (a, i) {
      if (!a.id) a.id = i === 0 ? 'a1' : accountIdFor(a.name || 'account', out);
      if (!a.name) a.name = '帳戶 ' + (i + 1);
    });
    /* de-dupe ids after assignment */
    var seenId = {};
    out.forEach(function (a) {
      if (seenId[a.id]) a.id = accountIdFor(a.name, out);
      seenId[a.id] = 1;
    });
    return out;
  }
  function legacyAccountKeys(dump) {
    return Object.keys(dump || {}).filter(isLegacyAccountKey);
  }
  /* The new format counts as migrated only when reading it back
     yields every recovered refresh token. */
  function verifyAccountsPersisted(raw, accounts) {
    var back = parseStoredAccounts(raw);
    if (!(accounts || []).length) return back.length === 0;
    if (!back.length || back.length < (accounts || []).length)
      return false;
    return (accounts || []).every(function (a) {
      return back.some(function (b) { return b.refresh === a.refresh; });
    });
  }
  function accountDiagText(diag) {
    diag = diag || {};
    return '帳戶恢復：共 ' + (diag.total || 0) + ' 個（新格式 ' +
      (diag.current || 0) + '、舊格式 ' + (diag.legacy || 0) + '）' +
      (diag.total
        ? (diag.verified ? '，新格式已寫入並驗證'
                         : '，新格式未驗證，舊資料保留') : '');
  }
  /* Merge per-account libraries; dedupe by account+item id (Graph item
     ids are only unique inside one drive). */
  function mergeAccountLibraries(parts) {
    var videos = [], subtitles = [], keyFile = null, seen = {};
    (parts || []).forEach(function (part) {
      if (!part || typeof part !== 'object') return;
      var partVideos = tagAccountItems(part.videos, part);
      var partSubs = tagAccountItems(part.subtitles, part);
      var partKey = (part.keyFile && typeof part.keyFile === 'object')
        ? tagAccountItems([part.keyFile], part)[0] : null;
      partVideos.forEach(function (v) {
        var k = itemUid(v);
        if (!seen[k]) { seen[k] = 1; videos.push(v); }
      });
      partSubs.forEach(function (v) {
        var k = 'sub|' + itemUid(v);
        if (!seen[k]) { seen[k] = 1; subtitles.push(v); }
      });
      if (!keyFile && partKey) keyFile = partKey;
    });
    return { videos: videos, subtitles: subtitles, keyFile: keyFile };
  }
  function findResume(store, item) {
    if (!store || !item) return null;
    return store[itemUid(item)] || store[item.id] || null;
  }
  /* Next episode in playback order (v1.4.1): episodes sorted by
     season then episode, so normal seasons roll S1 finale -> S2E1
     and year-grouped variety rolls 2010 last -> 2011 first.
     Current item matched by account-aware uid (same Graph id in
     two drives must not match the wrong account's episode).
     Returns the next rec, or null at the end / unknown item. */
  function nextEpisodeRec(entry, item) {
    if (!entry || !item || !entry.episodes || !entry.episodes.length)
      return null;
    var eps = entry.episodes.slice().sort(function (a, b) {
      return seasonSortKey(a.season) - seasonSortKey(b.season) ||
        a.episode - b.episode || (a.part || 0) - (b.part || 0); });
    for (var i = 0; i < eps.length; i++) {
      if (itemUid(eps[i].item) !== itemUid(item)) continue;
      /* a double-episode file already covered up to episodeEnd, so
         auto-next must not replay a separate copy of a covered ep */
      var covered = eps[i].episodeEnd ||
        (eps[i].parsed && eps[i].parsed.episodeEnd) || eps[i].episode;
      for (var j = i + 1; j < eps.length; j++) {
        /* split parts (v1.9.1): after 第1集（上） the next is
           第1集（下）, not episode 2; a whole-episode file (part 0)
           still covers its split copies, so they are skipped. */
        if (seasonSortKey(eps[j].season) === seasonSortKey(eps[i].season) &&
            eps[j].episode === eps[i].episode && (eps[i].part || 0) > 0 &&
            (eps[j].part || 0) > (eps[i].part || 0)) return eps[j];
        if (seasonSortKey(eps[j].season) !== seasonSortKey(eps[i].season) ||
            eps[j].episode > covered) return eps[j];
      }
      return null;
    }
    return null;
  }
  /* --- skip intro (learned, Netflix-style) ---
     TMDB has no intro timestamps, so we never pretend to know: the
     first manual fast-forward / skip-button landing inside the
     opening is remembered per series (per season; year-grouped
     variety shares one learned intro across years), later episodes
     auto-skip to it. Movies never learn or auto-skip. */
  function introKeyFor(entry, season) {
    if (!entry) return '';
    var group = isYearSeason(season) ? 'year'
      : ('s' + (season == null ? 1 : season));
    return entry.key + '|' + group;
  }
  function shouldShowSkipIntro(opts) {
    opts = opts || {};
    return !!(opts.isSeries && !opts.countdown &&
      opts.currentTime != null && opts.currentTime < 90 &&
      (opts.duration == null || !opts.duration || opts.duration > 300));
  }
  /* Where an auto-skip may jump to, or 0 for no jump. Never jumps
     backwards: a resume point past the intro stays put. */
  function introSkipTarget(opts) {
    opts = opts || {};
    if (!opts.isSeries || !opts.autoSkip) return 0;
    var learned = opts.learned || 0;
    if (learned < 5 || learned > 300) return 0;
    var at = opts.currentTime || 0;
    if (at >= learned - 2) return 0;      /* already past the intro */
    if (opts.resumeAt && opts.resumeAt >= learned - 2) return 0;
    if (opts.duration && learned >= opts.duration - 30) return 0;
    return learned;
  }
  /* A manual forward seek is an intro-learning candidate only when
     it starts inside the opening window and lands plausibly at the
     end of an intro. Repeated seeks update the candidate; the
     caller finalizes it once playback settles at the landing. */
  function introLearnCandidate(opts) {
    opts = opts || {};
    if (!opts.isSeries || opts.alreadyLearned) return 0;
    var from = opts.fromTime, to = opts.toTime;
    if (from == null || to == null) return 0;
    if (from > 180 || to <= from + 3) return 0;
    if (to < 5 || to > 300) return 0;
    if (opts.duration && to >= opts.duration - 30) return 0;
    return Math.round(to);
  }
  /* Yellow-key plan (v1.10.34, playback): skipIntro used to jump
     +60s from ANY position — pressing yellow 40 minutes in (or on
     a movie, where it silently did nothing; green with no next
     episode was likewise a silent dead key on both platforms)
     lost the viewer's place while toasting 已跳過片頭. Now the
     jump only happens inside the opening: to the learned landing
     while still before it, or +60s inside the 180s learn window
     when nothing is learned yet. Every other press explains
     itself and never moves playback. Short clips (<=300s, where
     the skip button never shows) and junk learned values are
     guarded the same way introSkipTarget guards auto-skip. */
  function skipIntroPlan(opts) {
    opts = opts || {};
    if (!opts.isSeries)
      return { action: 'toast',
        message: '電影無片頭可跳（黃色鍵係劇集跳片頭）' };
    var from = +opts.currentTime;
    if (!isFinite(from) || from < 0) from = 0;
    var dur = +opts.duration || 0;
    if (dur > 0 && dur <= 300)
      return { action: 'toast', message: '呢條片太短，唔跳片頭' };
    var learned = +opts.learnedIntro || 0;
    if (learned >= 5 && learned <= 300) {
      if (from >= learned)
        return { action: 'toast',
          message: '已過片頭（約 ' + fmtTime(learned) +
            '），唔會跳走而家位置' };
      var lt = seekClampTarget(learned, dur);
      if (lt <= from)
        return { action: 'toast', message: '已接近片尾，唔跳片頭' };
      return { action: 'jump', target: lt, learned: true };
    }
    if (from > 180)
      return { action: 'toast',
        message: '已過片頭範圍，唔會跳走而家位置（快進用 ▶／▲）' };
    var target = seekClampTarget(from + 60, dur);
    if (target <= from)
      return { action: 'toast', message: '已接近片尾，唔跳片頭' };
    return { action: 'jump', target: target, learned: false };
  }
  /* Green key with nowhere to go (v1.10.34): explain instead of
     the old silent no-op (last episode / movie, both platforms). */
  function noNextEpisodeToast(isSeries) {
    return isSeries ? '已經係最後一集，無下一集'
      : '電影無下一集（綠色鍵係劇集下一集）';
  }
  /* --- auto next episode trigger (pure state machine) ---
     Real-TV failure: relying on 'ended' alone misses episodes where
     the stream stalls at the tail or the native player took over.
     Card shows in the last 20s (Netflix-style), countdown starts on
     ended OR timeupdate within the last second; cancelling with
     back suppresses auto-next for this episode; seeking back out
     of the tail hides the card and re-arms. */
  function nextEpisodeAction(state, sample) {
    state = state || {}; sample = sample || {};
    if (!sample.hasNext || state.cancelled || state.counting)
      return 'none';
    var d = sample.duration || 0, t = sample.currentTime || 0;
    var remaining = d ? d - t : null;
    if (sample.ended || (remaining != null && remaining <= 1 &&
        t > 0 && !sample.paused)) {
      if (sample.autoNext === false)
        return state.cardShown ? 'none' : 'show-card';
      return 'start-countdown';
    }
    if (remaining != null && remaining <= 20 && remaining > 1 &&
        t > 0 && !state.cardShown)
      return 'show-card';
    if (state.cardShown && remaining != null && remaining > 30)
      return 'hide-card';
    return 'none';
  }
  /* Native-player fallback (LG photo/video app, Samsung AVPlay):
     on return, auto-next only when elapsed time proves the episode
     actually finished (duration from Graph video facet / HTML5).
     Backing out early must never jump to the next episode. */
  /* Playback route decided BEFORE pressing play, from container +
     Graph video facet (fourCC/audioFormat) + filename codec hints.
     webOS HTML5 silently rejects some MKV container/codec combos
     (black screen, networkState 0) — those go straight to the TV's
     native player instead of wasting 6s. Samsung AVPlay handles
     MKV well, so it is preferred there and keeps our OSD on top.
     Never claim HTML5 plays every MKV; never require transcoding. */
  function codecHints(item) {
    var v = (item && item.video) || {};
    var name = String((item && item.name) || '');
    var text = (v.fourCC + ' ' + v.audioFormat + ' ' + name).toLowerCase();
    var audio = /dts[- ]?hd|dts[- ]?ma/.test(text) ? 'DTS-HD'
      : /\bdts\b|dts[-_. ]/.test(text) ? 'DTS'
      : /truehd|true[- ]?hd/.test(text) ? 'TrueHD'
      : /eac3|e-ac-3|ddp|dolby digital plus/.test(text) ? 'E-AC-3'
      : /\bac3\b|dolby digital/.test(text) ? 'AC3'
      : /\baac\b/.test(text) ? 'AAC' : '';
    var video = /av1/.test(text) ? 'AV1'
      : /h265|hevc|x265/.test(text) ? 'HEVC'
      : /h264|avc|x264/.test(text) ? 'H.264'
      : /vp9/.test(text) ? 'VP9' : '';
    return { audio: audio, video: video };
  }
  function playbackPlan(item, platform) {
    /* v1.10.38: route by EFFECTIVE container — a disguised
       .m11111kv is MKV and goes native-first like any MKV; a
       facet/mime-proven video with no known container also goes
       native/AVPlay (HTML5 would just black-screen on it). */
    var ext = containerExt(item);
    var h = codecHints(item);
    var codecs = [h.video, h.audio].filter(Boolean).join(' / ');
    var riskyAudio = /DTS|TrueHD/.test(h.audio);
    var nativeFirst = platform !== 'web' && (!ext || NATIVE_FIRST_EXTS.indexOf(ext) >= 0);
    if (platform === 'tizen') {
      if (nativeFirst || riskyAudio)
        return { route: 'avplay', ext: ext, codecs: codecs,
          label: 'AVPlay 播放' + (codecs ? '（' + codecs + '）' : ''),
          reason: 'Samsung AVPlay 播呢種容器／編碼較穩定，保留 app 畫面顯示' };
      return { route: 'html5', ext: ext, codecs: codecs, label: '',
        reason: '' };
    }
    if (nativeFirst || riskyAudio || h.video === 'AV1')
      return { route: 'native', ext: ext, codecs: codecs,
        label: '內置播放' + (codecs ? '（' + codecs + '）' : ''),
        reason: 'webOS 內置 HTML5 播放器未必支援呢種' +
          (ext ? ' ' + ext.toUpperCase() + ' 容器' : '容器') +
          (codecs ? '／編碼（' + codecs + '）' : '') +
          '，直接交電視內置播放器，唔使等黑畫面' };
    return { route: 'html5', ext: ext, codecs: codecs, label: '',
      reason: '' };
  }
  /* Estimated native-player position on return: resume offset +
     wall-clock elapsed, capped at duration. Exact when AVPlay
     reports its position (caller passes reportedPosition). */
  function nativeEstimatedPosition(opts) {
    opts = opts || {};
    if (opts.reportedPosition > 0)
      return opts.duration
        ? Math.min(opts.reportedPosition, opts.duration)
        : opts.reportedPosition;
    var elapsed = Math.max(0, ((opts.now || 0) - (opts.launchedAt || 0)) / 1000);
    var pos = (opts.startPosition || 0) + elapsed;
    return opts.duration ? Math.min(pos, opts.duration) : pos;
  }
  /* Long-pause guard (v1.10.29, playback): LG's native player
     reports no position, so the return estimate is wall clock.
     Pausing inside it for an hour (dinner, phone call) then
     backing out mid-episode made elapsed alone "prove" the
     episode finished — auto-next fired and the resume record
     was saved at duration (marked done), losing the real
     place. Elapsed beyond when the title would have ended,
     plus a grace window for sitting on the end screen, proves
     a pause happened, not a finish: offer the next-episode
     card instead of auto-jumping, and keep the last known
     position rather than fabricating done. AVPlay's reported
     position is exact and bypasses the guard entirely. */
  var NATIVE_RETURN_OVERSHOOT_SEC = 600;
  function nativeReturnOvershoot(opts) {
    opts = opts || {};
    if (opts.reportedPosition > 0 || !opts.duration ||
        !opts.launchedAt) return 0;
    var elapsed = ((opts.now || 0) - opts.launchedAt) / 1000;
    return elapsed - (opts.duration - (opts.startPosition || 0));
  }
  function nativeReturnSavePosition(opts) {
    opts = opts || {};
    if (nativeReturnOvershoot(opts) > NATIVE_RETURN_OVERSHOOT_SEC)
      return opts.startPosition || 0;
    return nativeEstimatedPosition(opts);
  }
  function nativeReturnDecision(opts) {
    opts = opts || {};
    if (!opts.hasNext || !opts.launchedAt) return 'none';
    var elapsed = ((opts.now || 0) - opts.launchedAt) / 1000;
    if (elapsed < 30) return 'none';
    if (nativeReturnOvershoot(opts) > NATIVE_RETURN_OVERSHOOT_SEC)
      return 'show-card';   /* paused long: offer, never auto-jump */
    var pos = nativeEstimatedPosition(opts);
    if (opts.duration && pos >= opts.duration - 90)
      return opts.autoNext === false ? 'show-card'
        : 'start-countdown';
    if (opts.duration && pos < opts.duration - 90) return 'stay';
    return 'show-card';   /* unknown duration: offer, never auto-jump */
  }
  /* --- playback error / stall recovery (v1.6.0) ---
     Real gap before this: an HTML5 stream that died mid-playback
     (expired downloadUrl on a long movie, network drop) got ONE
     fresh-URL retry, then a dead-end toast; a stream that stalled
     forever (spinner, currentTime frozen, readyState < 3) got no
     recovery at all — only readyState 0 at exactly 6s handed over
     to native. Recovery ladder, decided purely here:
       decode / src-not-supported error (MediaError 3/4): a fresh
         URL cannot fix a codec the pipeline rejects -> straight
         to native (LG) / AVPlay (Samsung) at the exact position.
       network / aborted / unknown error, or a long stall: fresh
         downloadUrl reload at the exact position first (the usual
         cause is an expired URL), native only if that also fails.
       native already tried: give up with a toast, never loop.
     Paused/ended never auto-recovers (the user is in control; a
     later play press re-errors if the stream is really dead).
     A route that is already native/AVPlay is not ours to recover.
     After a fresh-URL reload plays 30s past the recovery point
     the ladder resets, so a second expiry later in the same long
     movie recovers the same way instead of jumping to native. */
  function playbackRecovery(state, event) {
    state = state || {}; event = event || {};
    var next = { freshTried: !!state.freshTried,
                 nativeTried: !!state.nativeTried };
    if (event.paused || event.ended || event.route !== 'html5')
      return { action: 'none', state: next };
    var decode = event.type === 'error' &&
      (event.code === 3 || event.code === 4);
    if (!decode && !next.freshTried) {
      next.freshTried = true;
      return { action: 'fresh-url', state: next };
    }
    if (!next.nativeTried) {
      next.nativeTried = true;
      return { action: 'native', state: next };
    }
    return { action: 'give-up', state: next };
  }
  /* 30s of real progress past the recovery point re-arms the
     fresh-URL step (nativeTried is left alone: once native took
     over, the HTML5 element is abandoned for this episode). */
  function recoveryProgress(state, basePos, currentTime) {
    state = state || {};
    if (state.freshTried && basePos != null &&
        currentTime - basePos >= 30)
      return { freshTried: false, nativeTried: !!state.nativeTried,
               reset: true };
    return { freshTried: !!state.freshTried,
             nativeTried: !!state.nativeTried, reset: false };
  }
  /* Player session guard (v1.7.0): every playVideo() is a session.
     Async work started by one episode (fresh downloadUrl fetch,
     error/stall recovery, the 6s native fallback, subtitle load,
     native-player bridge callback, timers) must never act after
     the user has moved on — checking screen==='player' is NOT
     enough, because the next episode is also screen 'player':
     a slow fresh-URL reply for episode 1 could restart episode 1
     (detached <video>, double audio) over episode 2, and the 6s
     fallback could launch the previous title in the native
     player over the new one. begin() invalidates the previous
     session; end(id) invalidates only if id is still current,
     so a stale cleanup can never kill the live session. */
  function createPlayerSession() {
    var current = 0;
    return {
      begin: function () { current += 1; return current; },
      end: function (id) { if (id && id === current) current += 1; },
      isCurrent: function (id) { return !!id && id === current; }
    };
  }
  /* Stall watchdog, sampled once a second by the caller. A stall
     is: not paused/ended and currentTime has not advanced
     >= 0.5s for STALL_RECOVER_MS (frozen picture / spinner) —
     or, before playback ever started, no first frame within
     STALL_START_MS of pressing play (metadata loaded but pipeline
     never produces a frame; the old check only caught
     readyState 0 at 6s). Data-ready (readyState >= 3) with no
     first frame is a slow start only for a while: before v1.7.5
     it was exempt forever, so a wedged pipeline that buffered
     data but never produced a frame hung on the spinner with no
     recovery at all. Now STALL_READY_MS of data-ready silence
     (readySince, reset by pause/grace/progress) also recovers,
     into the same fresh-URL -> native/AVPlay ladder.
     graceUntil suppresses recovery while a seek / recovery
     reload is legitimately loading. Returns the next watchdog
     state plus action 'recover' | 'none'; after a recover the
     caller sets a fresh grace period. */
  var STALL_RECOVER_MS = 15000;
  var STALL_START_MS = 12000;
  var STALL_READY_MS = 20000;
  function stallDecision(watch, sample) {
    watch = watch || {}; sample = sample || {};
    var now = sample.now || 0;
    var t = sample.currentTime || 0;
    var next = {
      startedAt: watch.startedAt != null ? watch.startedAt : now,
      anchorTime: watch.anchorTime != null ? watch.anchorTime : t,
      lastAdvanceAt: watch.lastAdvanceAt != null
        ? watch.lastAdvanceAt : now,
      graceUntil: watch.graceUntil || 0,
      readySince: watch.readySince != null ? watch.readySince : null,
      hasStarted: !!watch.hasStarted || !!sample.hasStarted };
    if (t - next.anchorTime >= 0.5 || t < next.anchorTime - 2) {
      /* real progress, or a seek backwards: re-anchor */
      next.anchorTime = t;
      next.lastAdvanceAt = now;
      next.readySince = null;
      if (t > 0) next.hasStarted = true;
    }
    if (sample.paused || sample.ended || now < next.graceUntil) {
      /* not stalled right now; do not let idle time accumulate
         into an instant recovery when playback resumes */
      next.readySince = null;
      next.lastAdvanceAt = Math.max(next.lastAdvanceAt,
        Math.min(now, next.lastAdvanceAt + 1000));
      if (sample.paused || sample.ended) next.lastAdvanceAt = now;
      return { action: 'none', watch: next };
    }
    if (!next.hasStarted) {
      if (sample.readyState != null && sample.readyState >= 3) {
        /* data ready but no frame yet: slow start for a while,
           wedged pipeline after STALL_READY_MS (v1.7.5) */
        if (next.readySince == null) next.readySince = now;
        return { action: now - next.readySince >= STALL_READY_MS
                   ? 'recover' : 'none', watch: next };
      }
      next.readySince = null;
      return { action: now - next.startedAt >= STALL_START_MS
                 ? 'recover' : 'none', watch: next };
    }
    return { action: now - next.lastAdvanceAt >= STALL_RECOVER_MS
               ? 'recover' : 'none', watch: next };
  }
  /* Countdown card data: still + episode title + one-line summary.
     Never a filename. */
  function nextEpisodeCard(entry, rec, meta) {
    if (!entry || !rec) return null;
    meta = meta || {};
    var epMeta = meta.episodes &&
      meta.episodes[episodeMetaKey(rec.season, rec.episode)];
    var title = formatPlayerTitle({
      title: displayTitles(entry, meta).title,
      season: rec.season, episode: rec.episode,
      episodeLabel: rec.label || '', airDate: rec.airDate || '',
      episodeName: (epMeta && epMeta.name) || '' });
    var summary = (epMeta && epMeta.summary) || meta.summary || '';
    if (summary.length > 90) summary = summary.slice(0, 90) + '…';
    return { title: title, summary: summary,
             still: episodeStill(rec, epMeta) };
  }
  /* --- coalesced seek (v1.5.7) ---
     Every ◀▶/▲▼/rw/ff press used to seek immediately; on a
     OneDrive stream each seek is a fresh range request, so a burst
     of presses stuttered badly. Presses now accumulate a target
     position and the caller performs ONE seek after a 700ms pause
     (long enough to tap several times, short enough to feel
     responsive), showing the target in the OSD meanwhile. The
     accumulator is pure: the caller owns the timer and the actual
     currentTime assignment, tests drive press/flush/cancel. */
  var SEEK_COALESCE_MS = 700;
  /* Never seek into the last seconds: landing exactly on the end
     fires 'ended' and the auto-next countdown even though the user
     only meant "near the end", and TV seek accuracy is imprecise.
     10s margin on normal-length video, 2s on short clips. */
  var SEEK_END_MARGIN_SEC = 10;
  function seekEndMargin(duration) {
    return duration > 60 ? SEEK_END_MARGIN_SEC : 2;
  }
  /* Clamp a seek target to [0, duration - margin]. Unknown
     duration (0/NaN/Infinity): only the lower bound is clamped,
     the seek still coalesces — no worse than the old immediate
     seek, with far fewer range requests. */
  function seekClampTarget(target, duration) {
    var t = +target;
    if (isNaN(t) || t < 0) t = 0;
    if (duration && isFinite(duration) && duration > 0) {
      var maxT = Math.max(0, duration - seekEndMargin(duration));
      if (t > maxT) t = maxT;
    }
    if (!isFinite(t)) t = 0;
    return t;
  }
  /* Digit keys jump to a percentage of the title (v1.10.9,
     playback): 0 = start, 5 = halfway, 9 = 90% — the YouTube/
     Netflix convention. Before this the number keys were dead in
     the player, so reaching the middle of a 2-hour film meant
     ~60 presses of +60s. Unknown duration returns null (the
     caller toasts instead of jumping blind); the target still
     respects the seek end margin, so 9 on a short clip never
     lands on 'ended'. */
  function isDigitKey(key) {
    return typeof key === 'string' && /^[0-9]$/.test(key);
  }
  function percentSeekTarget(digit, duration) {
    if (digit == null || digit === '') return null;
    var d = +digit;
    if (!isFinite(d) || d < 0 || d > 9 || Math.floor(d) !== d)
      return null;
    if (!duration || !isFinite(duration) || duration <= 0)
      return null;
    return seekClampTarget(duration * d / 10, duration);
  }
  /* Key auto-repeat (v1.10.15, stability): holding a remote key
     fires repeated keydown events. Direction / ff / rw / CH speed
     repeats are wanted (scroll, seek, step), but action keys must
     fire once per physical press — a held OK opened the detail,
     started playback, then toggled pause; a held back unwound
     several screens and fell through to exit; held colour keys
     flapped the watchlist/subtitles/next-episode, held playpause
     flapped pause, a held digit re-jumped. Only repeat-flagged
     events are suppressed, never a fresh press, so fast deliberate
     double-taps still work; a platform that never flags repeat is
     unchanged. The caller still preventDefaults a suppressed
     repeat so a held back landing on home cannot exit the app. */
  var REPEAT_ONCE_KEYS = { ok: 1, back: 1, red: 1, green: 1,
    yellow: 1, blue: 1, play: 1, pause: 1, playpause: 1, stop: 1,
    info: 1 };
  function keyRepeatSuppressed(key, isRepeat) {
    return !!isRepeat &&
      (!!REPEAT_ONCE_KEYS[key] || isDigitKey(key));
  }
  /* Playback speed (v1.10.13, playback): Netflix-style speed
     steps on the CH+/- keys — before this there was no speed
     control at all (playbackRate never touched, CH keys unmapped),
     so a slow-paced variety episode or a lecture could not be
     sped up, nor a dense scene slowed down. Steps clamp at both
     ends; a junk/off-list stored value normalises to 1x, and an
     off-list current speed snaps to the next step in the pressed
     direction instead of sticking. The preference persists across
     titles/episodes (localStorage), HTML5 applies it via
     playbackRate + defaultPlaybackRate (survives the fresh-URL
     reload), Samsung AVPlay via setSpeed dispatch; LG's native
     player is a separate app, so MKV there keeps its own speed. */
  var PLAYBACK_SPEEDS = [0.5, 0.75, 1, 1.25, 1.5, 1.75, 2];
  function normalizePlaybackSpeed(v) {
    var n = +v;
    return PLAYBACK_SPEEDS.indexOf(n) >= 0 ? n : 1;
  }
  function nextPlaybackSpeed(current, dir) {
    var n = +current;
    if (!isFinite(n) || n <= 0) n = 1;
    var i, best = null;
    for (i = 0; i < PLAYBACK_SPEEDS.length; i++) {
      var sp = PLAYBACK_SPEEDS[i];
      if (dir > 0 && sp > n && (best === null || sp < best)) best = sp;
      if (dir < 0 && sp < n && (best === null || sp > best)) best = sp;
    }
    if (best !== null) return best;
    return dir > 0 ? PLAYBACK_SPEEDS[PLAYBACK_SPEEDS.length - 1]
                   : PLAYBACK_SPEEDS[0];
  }
  function speedLabel(v) {
    return normalizePlaybackSpeed(v) + '\u00d7';
  }
  /* Playback info line (v1.10.19, playback): the info key was a
     dead key and the OSD only showed elapsed/remaining, so "what
     time does this finish" meant mental arithmetic that ignored
     the playback speed. Ends-at divides the remaining time by
     the speed; paused or unknown duration never invents a finish
     time. Resolution is only shown when the decoder reports it
     (AVPlay/native may not), subtitle state names a missing
     sidecar instead of pretending, and the route is named so an
     MKV on AVPlay/native is never dressed up as HTML5. */
  function playbackInfoLine(opts) {
    opts = opts || {};
    var parts = [];
    var now = +opts.nowMs || Date.now();
    var dur = +opts.duration || 0, pos = +opts.position || 0;
    var speed = normalizePlaybackSpeed(opts.speed);
    if (opts.paused) parts.push('已暫停');
    else if (dur > 0 && pos < dur) {
      var ends = new Date(now + (dur - pos) / speed * 1000);
      var hh = ('0' + ends.getHours()).slice(-2);
      var mm = ('0' + ends.getMinutes()).slice(-2);
      var dayMs = 24 * 60 * 60 * 1000;
      var tomorrow = Math.floor((ends.getTime() -
        ends.getTimezoneOffset() * 60000) / dayMs) >
        Math.floor((now - new Date(now).getTimezoneOffset() * 60000) / dayMs);
      parts.push('預計 ' + (tomorrow ? '明日 ' : '') + hh + ':' + mm +
        ' 播完');
    }
    if (+opts.width > 0 && +opts.height > 0)
      parts.push(Math.round(opts.width) + '\u00d7' +
        Math.round(opts.height));
    if (speed !== 1) parts.push('速度 ' + speedLabel(speed));
    if (opts.route === 'avplay') parts.push('AVPlay 播放');
    else if (opts.route === 'native') parts.push('內置播放');
    if (opts.hasTrack === false) parts.push('無外掛字幕');
    else if (opts.hasTrack) parts.push(opts.subsOn ? '字幕開' : '字幕關');
    return parts.join('　·　');
  }
  function createSeekAccumulator() {
    var pending = null;   /* {from, target, delta, duration} */
    function snapshot() {
      if (!pending) return null;
      return { from: pending.from, target: pending.target,
               delta: pending.delta, duration: pending.duration,
               delay: SEEK_COALESCE_MS,
               noop: Math.abs(pending.delta) < 0.5 };
    }
    return {
      /* One remote press. The first press anchors `from` at the
         current position; later presses accumulate onto the
         pending target (the video itself has not moved yet), so
         direction reversals net out. The stored target is clamped
         on every press, so reversing after hitting a bound moves
         immediately instead of unwinding invisible overshoot. */
      press: function (currentTime, delta, duration) {
        var d = (duration && isFinite(duration) && duration > 0)
          ? duration : 0;
        if (!pending) {
          var from = +currentTime;
          if (!isFinite(from) || from < 0) from = 0;
          pending = { from: from, target: from, delta: 0, duration: d };
        }
        if (d) pending.duration = d;   /* duration may arrive late */
        var step = +delta || 0;
        var next = seekClampTarget(pending.target + step,
                                   pending.duration);
        /* Already inside the end margin: a forward press stays put
           instead of rewinding to duration-margin. */
        if (step > 0 && next < pending.target) next = pending.target;
        pending.target = next;
        pending.delta = pending.target - pending.from;
        return snapshot();
      },
      pending: snapshot,
      /* Pause elapsed: hand back the one seek to perform (or a
         noop when presses netted to ~zero) and clear. A second
         flush returns null — one burst, at most one seek. */
      flush: function () {
        var out = snapshot();
        pending = null;
        return out;
      },
      /* Back / next episode / leaving the player / skip-intro:
         drop the pending seek so it never fires in the wrong
         episode. Returns whether one was pending. */
      cancel: function () {
        var had = !!pending;
        pending = null;
        return had;
      }
    };
  }
  /* OSD line while accumulating: direction + accumulated seconds,
     target / total, progress %. Never a filename. Unknown
     duration omits total and %. */
  function seekOsdText(p) {
    if (!p) return '';
    var secs = Math.round(p.delta || 0);
    var head = secs > 0 ? '快進 +' + secs + ' 秒'
      : secs < 0 ? '快退 ' + secs + ' 秒'
      : '±0 秒';
    var text = head + '　' + fmtTime(p.target);
    if (p.duration) {
      var pct = Math.round(Math.min(100, Math.max(0,
        p.target / p.duration * 100)));
      text += ' / ' + fmtTime(p.duration) + '（' + pct + '%）';
    }
    return text;
  }
  /* How a seek interacts with the next-episode card/countdown.
     Seeking during the countdown means "I want to watch more of
     this episode": stop the countdown immediately (before the
     coalesce pause elapses, so it cannot fire mid-burst) but do
     NOT mark it cancelled — reaching the end again re-arms it.
     Seeking back well before the tail hides the card (it re-shows
     in the last 20s); landing near the tail keeps it. */
  function seekNextInteraction(state, target, duration) {
    state = state || {};
    if (state.counting) return 'stop-countdown';
    if (state.cardShown && duration && duration - target > 30)
      return 'hide-card';
    return 'keep';
  }
  /* Transport keys while the next-episode card/countdown is up
     (v1.8.0). Before this, pause during the 10s countdown did
     nothing to the timer on either platform — auto-next fired
     anyway; play/pause on LG restarted the finished episode from
     0 and still jumped, while on Samsung it jumped instantly.
     One rule set for both: pause/play-pause during the countdown
     HOLDS it (timer stops, card stays, not cancelled — play
     again at the tail re-arms, OK/green plays next now, back
     cancels for good); play during the countdown, or play/
     play-pause on the held card after the episode ended, plays
     the next episode instead of restarting this one. Everything
     else passes through to normal transport (e.g. pausing in
     the last-20s card window just pauses). */
  function nextCardKeyAction(key, state) {
    state = state || {};
    if (!state.counting && !state.cardShown) return 'pass';
    if (key === 'back' || key === 'stop') return 'cancel-next';
    if (key === 'ok') return 'next';
    if (state.counting) {
      if (key === 'pause' || key === 'playpause')
        return 'hold-countdown';
      if (key === 'play') return 'next';
      return 'pass';
    }
    if (state.ended && (key === 'play' || key === 'playpause'))
      return 'next';
    return 'pass';
  }

  /* --- in-app native control: Samsung AVPlay (v1.6.5) ---
     Real gap before this: AVPlay plays INSIDE the app (MKV route),
     but every remote key still drove the idle HTML5 <video> —
     pause/seek/skip-intro did nothing to the picture, the reported
     AVPlay position was never saved (back lost the resume point),
     and stop / next-episode left AVPlay playing over the home
     screen or the next (HTML5) episode. LG's native player is a
     separate app, so keys never reach us there; this mapping only
     applies when opts.nativeActive (Tizen AVPlay actually running).
     Colour keys keep their meanings: green next, yellow skip
     intro, red subtitles, blue watchlist (v1.10.4: blue used to
     be a dead key in the player, unlike home/detail). */
  function nativeKeyAction(key, opts) {
    opts = opts || {};
    if (!opts.nativeActive) return { action: 'html5', delta: 0 };
    var card = !!(opts.counting || opts.cardShown);
    if (key === 'back' || key === 'stop')
      return { action: card ? 'cancel-next' : 'stop-native', delta: 0 };
    /* same countdown transport rules as HTML5 (v1.8.0): pause
       holds the countdown instead of letting it fire, play on
       the held/ended card goes next, never restarts */
    var nca = nextCardKeyAction(key, opts);
    if (nca === 'hold-countdown')
      return { action: 'hold-next', delta: 0 };
    if (nca === 'next') return { action: 'next', delta: 0 };
    if (key === 'ok' || key === 'playpause')
      return { action: 'toggle-pause', delta: 0 };
    if (key === 'play') return { action: 'play', delta: 0 };
    if (key === 'pause') return { action: 'pause', delta: 0 };
    if (key === 'left' || key === 'rw')
      return { action: 'seek', delta: -10 };
    if (key === 'right' || key === 'ff')
      return { action: 'seek', delta: 10 };
    if (key === 'up') return { action: 'seek', delta: 60 };
    if (key === 'down') return { action: 'seek', delta: -60 };
    if (key === 'green')
      return { action: opts.hasNext ? 'next' : 'no-next', delta: 0 };
    if (key === 'yellow')
      return { action: 'skip-intro', delta: 0 };
    if (key === 'red') return { action: 'subtitles', delta: 0 };
    if (key === 'blue') return { action: 'watchlist', delta: 0 };
    if (key === 'speedup') return { action: 'speed', delta: 1 };
    if (key === 'speeddown') return { action: 'speed', delta: -1 };
    if (key === 'info') return { action: 'info', delta: 0 };
    if (isDigitKey(key))
      return { action: 'seek-percent', delta: 0, digit: +key };
    return { action: 'none', delta: 0 };
  }
  /* Back/stop pressed during AVPlay: record the position, then
     only auto-next when the position proves the episode is
     basically finished (same 90s tail as the LG native return);
     otherwise stay on the player screen with an OK-to-resume
     prompt — a second back exits. Unknown duration never jumps. */
  function nativeStopDecision(opts) {
    opts = opts || {};
    if (opts.hasNext && opts.duration &&
        opts.position >= opts.duration - 90)
      return opts.autoNext === false ? 'show-card'
        : 'start-countdown';
    return 'stay';
  }
  /* Periodic AVPlay resume saves: AVPlay reports its position
     continuously; persist it whenever it has moved >=10s since
     the last save (either direction), so even killing the app
     mid-episode keeps a fresh resume point. */
  function shouldSaveNativePosition(lastSaved, position) {
    if (!position || position <= 5) return false;
    if (!lastSaved) return true;
    return Math.abs(position - lastSaved) >= 10;
  }

  /* ----- my list / watchlist (v1.5.2, Netflix-style) -----
     Stored as { entryKey: addedAt }. Keys for titles temporarily
     missing (account invalid / not yet scanned) are kept, never
     pruned on read, so the list survives account hiccups. */
  function normalizeWatchlist(store) {
    var out = {};
    if (!store || typeof store !== 'object') return out;
    Object.keys(store).forEach(function (k) {
      var at = +store[k];
      if (k && isFinite(at) && at > 0) out[k] = at;
    });
    var keys = Object.keys(out).sort(function (a, b) {
      return out[b] - out[a];
    }).slice(0, 200);
    var capped = {};
    keys.forEach(function (k) { capped[k] = out[k]; });
    return capped;
  }
  function isInWatchlist(store, key) {
    return !!(store && key && store[key]);
  }
  function toggleWatchlist(store, key, at) {
    var next = normalizeWatchlist(store);
    if (!key) return { store: next, added: false };
    if (next[key]) { delete next[key]; return { store: next, added: false }; }
    next[key] = at || Date.now();
    return { store: normalizeWatchlist(next), added: true };
  }
  function watchlistEntries(all, store) {
    var byKey = {};
    (all || []).forEach(function (e) { if (e && e.key) byKey[e.key] = e; });
    var clean = normalizeWatchlist(store);
    return Object.keys(clean).sort(function (a, b) {
      return clean[b] - clean[a];
    }).map(function (k) { return byKey[k]; }).filter(Boolean);
  }

  /* ----- efficiency helpers (v1.5.1) ----- */
  /* JSON blob in storage parsed once and kept in memory; every tile
     used to re-parse the whole meta cache (up to 400 entries). */
  /* Local library search (v1.5.3): instant, no Graph search (proved
     unreliable on a real account, and it returned raw files). Matches
     display title, TMDB name/original name, alt/folder titles,
     category, genre and year. Simplified/traditional interchangeable
     (toTrad), case/punctuation-insensitive, multi-keyword AND.
     metaLookup: function(entry)->meta, or a map keyed by entry.key. */
  function normalizeSearchText(t) {
    return normalizeTitle(toTrad(t));
  }
  /* Episode search fields (v1.10.8, interface/search): search only
     knew title/category/genre/year, so an episode title from TMDB
     （金鐘國特輯） and every episode-number form （第5集 / S01E05 /
     E005) returned nothing even combined with the show name
     (probed). Names score below the show title; number markers
     match exactly only, so E5 never hits E50. Year-grouped
     variety (Running Man 2010) also answers to its TMDB season
     (S01E05), and a double episode answers to both numbers.
     Junk-shaped meta/episodes from an old cache are skipped. */
  function episodeSearchFields(entry, meta, wantMarkers) {
    var names = [], markers = {}, out = { names: names, markers: [] };
    var eps = meta && meta.episodes;
    if (eps && typeof eps === 'object') {
      Object.keys(eps).forEach(function (k) {
        var ep = eps[k];
        if (ep && typeof ep === 'object' && ep.name)
          names.push(normalizeSearchText(ep.name));
      });
    }
    /* v1.10.14: marker strings (~14 per episode) are the bulk of
       search cost; a title/episode-name query can never match one,
       so the caller may skip building them entirely. */
    if (wantMarkers === false) return out;
    function pad(n, w) {
      var t = String(n);
      while (t.length < w) t = '0' + t;
      return t;
    }
    (Array.isArray(entry && entry.episodes) ? entry.episodes : [])
      .forEach(function (rec) {
        if (!rec || typeof rec !== 'object') return;
        var first = Math.floor(+rec.episode);
        if (!isFinite(first) || first < 0) return;
        var last = Math.floor(+rec.episodeEnd);
        if (!isFinite(last) || last < first || last > first + 2)
          last = first;
        var seasons = [rec.season, tmdbSeasonFor(rec.season)];
        for (var epNo = first; epNo <= last; epNo++) {
          markers['第' + epNo + '集'] = 1;
          markers['e' + epNo] = 1;
          markers['e' + pad(epNo, 2)] = 1;
          markers['e' + pad(epNo, 3)] = 1;
          markers['ep' + epNo] = 1;
          markers['ep' + pad(epNo, 2)] = 1;
          seasons.forEach(function (sn) {
            if (sn == null || !isFinite(+sn)) return;
            markers['s' + sn + 'e' + epNo] = 1;
            markers['s' + pad(+sn, 2) + 'e' + pad(epNo, 2)] = 1;
            markers[sn + 'x' + epNo] = 1;
            if (+sn < 1900)
              markers['第' + sn + '季第' + epNo + '集'] = 1;
          });
        }
      });
    out.markers = Object.keys(markers);
    return out;
  }
  /* Search efficiency (v1.10.14): every search rebuilt normalised
     fields + ~14 marker strings per episode for EVERY entry
     (probed: 1300 entries / 6000 episodes = ~46ms per search on
     desktop, episode fields alone ~29ms; a TV CPU is far slower,
     and meta arrivals re-run the search row while searching).
     Now: markers build only when a token is marker-shaped, and
     normalised fields cache per entry object (WeakMap; entries are
     recreated on rescan, so no stale library). Meta is mutated in
     place in a few spots (name/genres/episodes), so the cache
     validates those refs/values and rebuilds on any change; a
     fresh meta object also invalidates. */
  /* Episode years for search (v1.10.40, search): year-grouped
     variety (Running Man/2026) only answered to the show's first
     year (entry.year 2010) and S2026E5 markers — "Running Man
     2026" and even bare "2026" returned nothing (probed), though
     the detail page groups those episodes under a 2026 tab.
     Distinct year-seasons and episode airDate years join the weak
     fields at the same weight as entry.year. Plain season numbers
     (1, 2) are NOT year tokens, so "某劇 2" stays empty instead of
     matching every second season; junk seasons/airDates from an
     old cache are skipped. Runs once per entry inside the cached
     search fields, so per-keystroke cost is unchanged. */
  function searchEpisodeYears(entry) {
    var seen = {}, out = [];
    (Array.isArray(entry && entry.episodes) ? entry.episodes : [])
      .forEach(function (rec) {
        if (!rec || typeof rec !== 'object') return;
        var sn = Math.floor(+rec.season);
        if (isYearSeason(sn) && !seen[sn]) {
          seen[sn] = 1; out.push(String(sn));
        }
        var m = /^(\d{4})-\d{2}-\d{2}/.exec(
          typeof rec.airDate === 'string' ? rec.airDate : '');
        if (m) {
          var y = +m[1];
          if (isYearSeason(y) && !seen[y]) {
            seen[y] = 1; out.push(String(y));
          }
        }
      });
    return out.sort();
  }
  function isEpisodeMarkerToken(t) {
    return /^(?:第\d+集|第\d+季第\d+集|e\d+|ep\d+|s\d+e\d+|\d+x\d+)$/
      .test(t || '');
  }
  var searchFieldCache =
    (typeof WeakMap !== 'undefined') ? new WeakMap() : null;
  function cachedSearchFields(e, meta) {
    var m = meta || {};
    if (searchFieldCache && e && typeof e === 'object') {
      var hit = searchFieldCache.get(e);
      if (hit && hit.metaRef === meta && hit.episodes === m.episodes &&
          hit.name === m.name && hit.originalName === m.originalName &&
          hit.genres === m.genres) return hit;
    }
    var rec = { metaRef: meta, episodes: m.episodes, name: m.name,
      originalName: m.originalName, genres: m.genres, markers: null,
      primary: [m.name, e.title].map(normalizeSearchText),
      secondary: [m.originalName, e.folderTitle]
        .concat(e.altTitles || []).map(normalizeSearchText),
      weak: [e.categoryHint, classifyEntry(e, m),
        strArray(m.genres).join(' '), e.year ? String(e.year) : '',
        e.type === 'series' ? '劇集' : '電影']
        .concat(searchEpisodeYears(e)).map(normalizeSearchText),
      names: null }; /* episode names lazy too (searchNamesFor) */
    if (searchFieldCache && e && typeof e === 'object')
      searchFieldCache.set(e, rec);
    return rec;
  }
  function searchNamesFor(e, rec) {
    if (!rec.names)
      rec.names = episodeSearchFields(e, rec.metaRef, false).names;
    return rec.names;
  }
  function searchMarkersFor(e, rec) {
    if (!rec.markers)
      rec.markers = episodeSearchFields(e, rec.metaRef, true).markers;
    return rec.markers;
  }
  function searchLibrary(entries, query, metaLookup) {
    /* 「第 5 集」typed with spaces is one keyword, not three;
       full-width digits fold before the merge (v1.10.8) */
    var tokens = foldFullWidth(query)
      .replace(/第\s*(\d+)\s*季\s*第\s*(\d+)\s*集/g, '第$1季第$2集')
      .replace(/第\s*(\d+)\s*集/g, '第$1集')
      .split(/\s+/).map(normalizeSearchText).filter(Boolean);
    if (!tokens.length) return [];
    function metaOf(e) {
      if (!metaLookup) return null;
      return typeof metaLookup === 'function'
        ? metaLookup(e) : metaLookup[e.key];
    }
    function fieldScore(norm, token, exact, prefix, inside) {
      if (!norm) return 0;
      if (norm === token) return exact;
      if (norm.indexOf(token) === 0) return prefix;
      if (norm.indexOf(token) >= 0) return inside;
      return 0;
    }
    var wantMarkers = tokens.some(isEpisodeMarkerToken);
    var scored = [];
    (entries || []).forEach(function (e) {
      if (!e) return;
      var f = cachedSearchFields(e, metaOf(e));
      var primary = f.primary, secondary = f.secondary, weak = f.weak;
      var total = 0;
      for (var i = 0; i < tokens.length; i++) {
        var best = 0;
        primary.forEach(function (n) {
          best = Math.max(best, fieldScore(n, tokens[i], 100, 80, 60));
        });
        secondary.forEach(function (n) {
          best = Math.max(best, fieldScore(n, tokens[i], 70, 55, 45));
        });
        weak.forEach(function (n) {
          best = Math.max(best, fieldScore(n, tokens[i], 20, 20, 20));
        });
        /* episode names score at most 50 and markers 35: when the
           title fields already beat that, building/scanning them
           cannot change the score, so skip (v1.10.14) */
        if (best < 50) searchNamesFor(e, f).forEach(function (n) {
          best = Math.max(best, fieldScore(n, tokens[i], 50, 40, 30));
        });
        if (best < 35 && wantMarkers &&
            searchMarkersFor(e, f).indexOf(tokens[i]) >= 0)
          best = 35;
        if (!best) return; /* every keyword must match somewhere */
        total += best;
      }
      scored.push({ entry: e, score: total });
    });
    scored.sort(function (a, b) {
      return b.score - a.score ||
        (b.entry.latestAt || 0) - (a.entry.latestAt || 0) ||
        titleCompare(a.entry.title, b.entry.title);
    });
    return scored.map(function (x) { return x.entry; });
  }
  /* Global error trap helpers (v1.10.39, stability): before this,
     any uncaught exception or unhandled rejection froze the
     screen silently — no toast, no record, nothing to report.
     The diag text is shown in settings and may be photographed,
     so it must never carry a secret: TMDB URLs embed api_key=
     and Graph/auth errors can embed tokens, so those values are
     masked before anything is stored or shown. */
  function formatCrashDiag(err, whenText) {
    var msg = '';
    if (err && err.message) msg = String(err.message);
    else if (typeof err === 'string') msg = err;
    else if (err) { try { msg = String(err); } catch (e) {} }
    if (!msg || msg === '[object Object]') msg = '未知錯誤';
    msg = msg.replace(
      /(api_key|access_token|refresh_token|client_secret|password|code)=[^&\s'"]+/gi,
      '$1=***').replace(/Bearer\s+\S+/gi, 'Bearer ***');
    if (msg.length > 240) msg = msg.slice(0, 240) + '…';
    return (whenText ? whenText + ' ' : '') + msg;
  }
  /* A repeating fault (e.g. every keypress) must not toast-spam
     over the picture: same message muted for 10s, a different
     error always shows at once. */
  var CRASH_TOAST_WINDOW_MS = 10000;
  function crashToastDecision(last, msg, now) {
    var show = !last || last.msg !== msg ||
      now - last.at >= CRASH_TOAST_WINDOW_MS;
    return { show: show,
      next: show ? { msg: msg, at: now } : last };
  }
  function cachedJsonStore(storage, key, sanitize) {
    var mem = null, loaded = false;
    return {
      get: function () {
        if (!loaded) {
          loaded = true;
          try { mem = JSON.parse(storage.getItem(key) || '{}'); }
          catch (e) { mem = {}; }
          /* v1.10.27: an array root passed the old typeof check,
             and named keys set on an array vanish in
             JSON.stringify — every save silently failed to
             persist across launches */
          if (!mem || typeof mem !== 'object' || Array.isArray(mem))
            mem = {};
          if (sanitize) mem = sanitize(mem);
        }
        return mem;
      },
      set: function (obj) {
        mem = (obj && typeof obj === 'object' && !Array.isArray(obj))
          ? obj : {};
        loaded = true;
        try { storage.setItem(key, JSON.stringify(mem)); } catch (e) {}
        return mem;
      },
      clear: function () {
        mem = {}; loaded = true;
        try { storage.removeItem(key); } catch (e) {}
      }
    };
  }
  /* uid -> entry index so the continue row is O(library + resume),
     not O(resume x library x episodes) with string building inside. */
  function entryIndexByItemUid(all) {
    var idx = {};
    (all || []).forEach(function (e) {
      if (e.item) idx[itemUid(e.item)] = e;
      (e.episodes || []).forEach(function (r) {
        if (r.item) idx[itemUid(r.item)] = e;
      });
    });
    return idx;
  }
  /* Coalesce bursts (poster metadata arriving) into one trailing
     action per quiet window instead of a full re-render per item. */
  function createCoalescer(windowMs) {
    var pending = false;
    return {
      request: function () {
        if (pending) return { action: 'already', delay: 0 };
        pending = true;
        return { action: 'schedule', delay: windowMs };
      },
      fired: function () { pending = false; },
      pending: function () { return pending; }
    };
  }
  /* Deferred persistence (v1.7.1): the meta cache holds up to 400
     entries (~0.5MB JSON with summaries/episode stills) and every
     arrival used to JSON.stringify + localStorage-write the WHOLE
     cache synchronously — a 250-title scan meant 250 full writes
     (~119MB stringified in simulation) blocking the main thread
     while Adams browses. Memory stays authoritative and instant;
     only the disk write is coalesced: flush after a quiet window,
     but never later than maxMs after the first unwritten change,
     so a killed app loses at most a few seconds of refetchable
     metadata. mark(now) returns the delay for the caller's timer;
     flush() reports whether a write is owed; cancel() drops the
     owed write (cache cleared — a late flush must not resurrect
     it). */
  var META_WRITE_WINDOW_MS = 1500, META_WRITE_MAX_MS = 6000;
  /* Home re-render on metadata arrival (v1.7.6): the old fixed
     900ms coalescer rebuilt the WHOLE home page (every row/tile,
     ~450 tiles for 250 titles) about once a second for the whole
     metadata scan — simulated 60 full rebuilds in a minute of
     arrivals every 250ms — while Adams was trying to browse.
     Posters already update in place instantly (applyMeta), so the
     full rebuild (titles/category rows) can wait for a quiet
     window like the meta disk write: 1.5s after the last arrival,
     never later than 6s after the first, i.e. ~10 rebuilds in
     that simulated minute and none lost. */
  var HOME_RENDER_WINDOW_MS = 1500, HOME_RENDER_MAX_MS = 6000;
  /* Detail-focus persistence (v1.9.4, efficiency): every D-pad
     press through an episode list (and every Magic Remote hover)
     used to prune-sort the whole focus store (up to 200 series)
     and JSON.stringify + localStorage-write it synchronously —
     probed at the cap: 100 presses = 100 writes, ~1.96MB
     stringified (~20KB each) on the keypress path, before the
     TV's own storage cost. The in-memory store is what
     detailStartFocus reads, so it still updates instantly; only
     the disk write coalesces (800ms quiet, 4s cap), with an
     immediate flush when playback starts, on leaving the detail
     page, and on pagehide/hide — so the remembered episode is
     never more than a few seconds of browsing behind. */
  var FOCUS_WRITE_WINDOW_MS = 800, FOCUS_WRITE_MAX_MS = 4000;
  function createDeferredWriter(windowMs, maxMs) {
    var dirty = false, firstAt = 0;
    return {
      mark: function (now) {
        if (!dirty) { dirty = true; firstAt = now; }
        return Math.max(0, Math.min(windowMs, maxMs - (now - firstAt)));
      },
      flush: function () {
        var owed = dirty; dirty = false; firstAt = 0; return owed;
      },
      cancel: function () { dirty = false; firstAt = 0; },
      pending: function () { return dirty; }
    };
  }
  /* Single-flight: concurrent callers with the same key share ONE
     in-flight promise. Token refresh needs this — Microsoft rotates
     refresh tokens, so parallel refreshes for one account can
     invalidate each other and look like a forced re-login. The slot
     clears on settle (success or failure) so later calls re-run. */
  function createSingleFlight() {
    var inflight = {};
    return {
      run: function (key, fn) {
        if (inflight[key]) return inflight[key];
        var p;
        try { p = Promise.resolve(fn()); }
        catch (e) { p = Promise.reject(e); }
        inflight[key] = p;
        function clear() { if (inflight[key] === p) delete inflight[key]; }
        p.then(clear, clear);
        return p;
      },
      pending: function (key) { return !!inflight[key]; }
    };
  }
  /* Graph throttling / transient failure retry policy (v1.5.5).
     Only 429/502/503/504 retry, at most 3 retries; honour a numeric
     Retry-After (seconds) but cap the wait so the TV never hangs,
     otherwise exponential backoff 1s/2s/4s. Returns ms or null. */
  function retryDelayMs(status, retryAfter, attempt) {
    if ([429, 502, 503, 504].indexOf(status) < 0) return null;
    if (!(attempt >= 0) || attempt >= 3) return null;
    var secs = parseFloat(retryAfter);
    if (isFinite(secs) && secs >= 0)
      return Math.min(Math.round(secs * 1000), 15000);
    return Math.min(1000 * Math.pow(2, attempt), 8000);
  }
  /* Fetch timeouts (v1.8.1, stability): NO fetch in the app had a
     deadline, so one hung connection (Wi-Fi drop mid-request,
     captive portal, stalled server) wedged things forever: the
     3 metadata slots never freed (posters stop for the whole
     session), the token-refresh single-flight never settled
     (every Graph call queues behind it), device-code polling
     stopped, and a scan sat on 更新中… with no error. Retry
     policy only fires on a response, never on silence. Every
     fetch now gets a total budget (headers + body: the abort
     timer keeps running after headers arrive, so a stalled body
     read aborts too; aborting a finished request is a no-op).
     Budgets are generous vs normal TV timings so slow-but-alive
     requests are not cut: auth 20s, Graph 30s/page, metadata
     15s, small file downloads (key file / subtitle) 20s. A
     timeout rejects like a network error, so existing recovery
     (poll re-try, meta placeholder, scan error state, delta ->
     full-scan fallback) takes over. No AbortController (very old
     Tizen): the race still bounds the wait for headers. */
  var FETCH_TIMEOUT_AUTH_MS = 20000, FETCH_TIMEOUT_GRAPH_MS = 30000,
    FETCH_TIMEOUT_META_MS = 15000, FETCH_TIMEOUT_FILE_MS = 20000;
  function fetchWithTimeout(fetchFn, url, opts, ms, AbortCtrl) {
    var ctrl = null;
    if (AbortCtrl) { try { ctrl = new AbortCtrl(); } catch (e) {} }
    var o = {};
    Object.keys(opts || {}).forEach(function (k) { o[k] = opts[k]; });
    if (ctrl) o.signal = ctrl.signal;
    return new Promise(function (resolve, reject) {
      var done = false;
      var timer = setTimeout(function () {
        if (ctrl) { try { ctrl.abort(); } catch (e) {} }
        if (!done) { done = true; reject(new Error('timeout')); }
      }, ms);
      var p;
      try { p = fetchFn(url, o); }
      catch (e) { clearTimeout(timer); reject(e); return; }
      Promise.resolve(p).then(function (r) {
        /* timer intentionally NOT cleared: it still bounds the
           body read; firing after completion is harmless */
        if (!done) { done = true; resolve(r); }
      }, function (e) {
        clearTimeout(timer);
        if (!done) { done = true; reject(e); }
      });
    });
  }
  /* Graph pagination guard (v1.8.6, stability): both paged readers
     (fetchAll for folder listings, deltaUpdate for incremental
     sync) followed @odata.nextLink with no cycle/page bound —
     fetchAll's only cap was item count, so a server/proxy bug
     returning empty pages with a repeating nextLink looped
     forever (probed: the loop is pure microtasks, it starves
     even timers; on the TV that is 更新中… forever plus an
     endless request stream, and the v1.8.1 timeout never fires
     because every page answers promptly). Delta also bypassed
     graphGet entirely: a 429/503 threw straight into a full
     traversal against the already-throttled server, and a 401
     (token revoked early) never got graphGet's refresh-retry.
     Now both readers share this collector and graphGet (401
     refresh + 429/503 Retry-After retry): a repeated nextLink
     or >GRAPH_MAX_PAGES pages rejects like a network error, so
     delta falls back to full scan and a folder listing fails
     that folder only, instead of wedging the session. 200
     pages at $top=200 is 40k entries — far above the 5000-item
     folder cap / 2000-video scan cap, so real libraries never
     trip it. maxItems keeps fetchAll's old stop-at-cap
     semantics (truncated, no extra request). */
  var GRAPH_MAX_PAGES = 200;
  function collectGraphPages(fetchPage, firstUrl, opts) {
    opts = opts || {};
    var maxPages = opts.maxPages > 0 ? Math.floor(opts.maxPages)
      : GRAPH_MAX_PAGES;
    var maxItems = opts.maxItems > 0 ? Math.floor(opts.maxItems) : 0;
    var items = [], seen = {}, pages = 0, deltaLink = '';
    function page(url) {
      if (seen[url]) return Promise.reject(new Error('page-loop'));
      seen[url] = 1;
      if (++pages > maxPages)
        return Promise.reject(new Error('too-many-pages'));
      var p;
      try { p = fetchPage(url); }
      catch (e) { return Promise.reject(e); }
      return Promise.resolve(p).then(function (j) {
        j = j || {};
        if (Array.isArray(j.value)) items = items.concat(j.value);
        if (j['@odata.deltaLink']) deltaLink = j['@odata.deltaLink'];
        if (maxItems && items.length >= maxItems)
          return { items: items.slice(0, maxItems),
            deltaLink: deltaLink, pages: pages, truncated: true };
        var next = j['@odata.nextLink'];
        if (next) return page(next);
        return { items: items, deltaLink: deltaLink,
          pages: pages, truncated: false };
      });
    }
    return page(firstUrl);
  }
  function homeFocusKey(headerFocus, area, row, col) {
    if (headerFocus >= 0) return 'header:' + headerFocus;
    if (area === 'hero') return 'hero';
    if (area === 'rows') return 'tile:' + row + ':' + col;
    return '';
  }
  function focusChange(prevKey, nextKey) {
    if (prevKey === nextKey) return { off: '', on: '' };
    return { off: prevKey || '', on: nextKey || '' };
  }

  /* Lazy home posters (v1.6.6, efficiency): renderHome builds every
     row and every tile (a title appears in its category row AND in
     劇集/電影, ~1.8x duplication), and posterHtml used to set
     background-image on ALL of them, so opening home fired hundreds
     of poster requests for tiles far below/right of the viewport
     (measured: 250 entries -> 450 tiles, ~14 visible). Posters now
     carry data-poster and only the window around the focus loads:
     the focus row a few columns behind/ahead, neighbouring rows
     from their start (their tracks sit at column 0). Moving focus
     hydrates the newly-entered window; placeholders show the clean
     title meanwhile, never a filename. */
  var POSTER_ROWS_BEHIND = 1, POSTER_ROWS_AHEAD = 2;
  var POSTER_COLS_BEHIND = 6, POSTER_COLS_AHEAD = 12;
  function posterHydrateRanges(focusRow, focusCol, rowLengths) {
    var lens = rowLengths || [];
    if (!lens.length) return [];
    var fr = Math.max(0, Math.min(lens.length - 1, focusRow || 0));
    var fc = Math.max(0, focusCol || 0);
    var ranges = [];
    for (var r = Math.max(0, fr - POSTER_ROWS_BEHIND);
         r <= Math.min(lens.length - 1, fr + POSTER_ROWS_AHEAD); r++) {
      var len = lens[r] || 0;
      if (!len) continue;
      var from = r === fr ? Math.max(0, fc - POSTER_COLS_BEHIND) : 0;
      var to = r === fr
        ? Math.min(len - 1, fc + POSTER_COLS_AHEAD)
        : Math.min(len - 1, POSTER_COLS_AHEAD);
      if (from > to) from = to;
      ranges.push({ row: r, from: from, to: to });
    }
    return ranges;
  }

  /* Lazy episode stills (v1.8.9, efficiency): renderDetail built
     one row per episode in the season with background-image set
     inline, so opening a long-running variety show (probed:
     Running Man shape, 800 episodes in one season, every one with
     a Graph thumbnail) fired ~800 still requests for ~2 visible
     rows, and paintDetailFocus re-scanned/toggled all 800 rows on
     every D-pad press. Stills now ride in data-still like home
     posters (v1.6.6) and only the window around the focused
     episode loads: a couple behind (the list shows the previous
     row) and a page-jump ahead (DETAIL_EP_PAGE = 10), so a jump
     lands on already-loading stills. Focus paint touches only the
     previously/newly focused element from a render-time cache,
     same as paintHomeFocus. */
  var EP_STILL_BEHIND = 2, EP_STILL_AHEAD = 10;
  function episodeStillRange(focusEp, count) {
    if (!count || count < 0) return null;
    var f = Math.max(0, Math.min(count - 1, focusEp || 0));
    return { from: Math.max(0, f - EP_STILL_BEHIND),
             to: Math.min(count - 1, f + EP_STILL_AHEAD) };
  }

  /* Lazy folder-grid thumbnails (v1.10.3, efficiency): home posters
     (v1.6.6) and episode stills (v1.8.9) already load only around
     the focus, but the folder/search grid set background-image on
     EVERY tile — a 600-file folder fired ~600 thumbnail requests
     for 15 visible tiles (3 rows x 5), and paintFocus re-scanned
     and toggled all 600 tiles on every D-pad press. Thumbs now
     ride in data-thumb and only the window around the focus row
     loads: the visible rows (focus row is the bottom visible row
     once scrolled, so 2 behind) plus two ff-page jumps ahead
     (ff = 3 rows), each at most once per render; focus paint
     touches only the previously/newly focused tile from a
     render-time cache. */
  var GRID_THUMB_ROWS_BEHIND = 2, GRID_THUMB_ROWS_AHEAD = 6;
  function gridThumbRange(focus, count, cols) {
    if (!count || count <= 0) return null;
    var c = Math.max(1, cols || 1);
    var f = Math.max(0, Math.min(count - 1, focus || 0));
    var row = Math.floor(f / c);
    return {
      from: Math.max(0, row - GRID_THUMB_ROWS_BEHIND) * c,
      to: Math.min(count - 1,
        (row + GRID_THUMB_ROWS_AHEAD + 1) * c - 1) };
  }

  /* Focus memory (v1.5.9): reopening a series used to land on
     episode 1 of the resume season, so a 100-episode show meant
     dozens of D-pad presses to get back. The detail page now
     starts on the episode the user last focused/played in that
     series (persisted), or the most recently watched episode,
     whichever is newer; a finished latest episode points at the
     next one. Returning home restores focus by title identity,
     not raw row/col, because rows rebuild (continue row appears,
     watchlist changes) and coordinates then point elsewhere. */
  function pruneFocusMemory(store, max) {
    var keys = Object.keys(store || {}).filter(function (k) {
      var v = store[k];
      return v && typeof v === 'object' && typeof v.itemUid === 'string' &&
        v.itemUid;
    });
    keys.sort(function (a, b) {
      return (store[b].at || 0) - (store[a].at || 0); });
    var out = {};
    keys.slice(0, max || 200).forEach(function (k) { out[k] = store[k]; });
    return out;
  }
  function detailStartFocus(entry, store, remembered) {
    if (!entry || entry.type !== 'series' || !entry.episodes ||
        !entry.episodes.length) return null;
    var eps = entry.episodes.slice().sort(function (a, b) {
      return seasonSortKey(a.season) - seasonSortKey(b.season) ||
        a.episode - b.episode; });
    function locate(rec, reason) {
      var list = (entry.seasons && entry.seasons[rec.season]) || [];
      var idx = list.indexOf(rec);
      return { season: rec.season, epIndex: idx < 0 ? 0 : idx,
               itemUid: itemUid(rec.item), reason: reason };
    }
    var memRec = null;
    if (remembered && typeof remembered.itemUid === 'string')
      eps.forEach(function (r) {
        if (itemUid(r.item) === remembered.itemUid) memRec = r; });
    var latestRec = null, latestResume = null;
    eps.forEach(function (r) {
      var e = findResume(store, r.item);
      if (e && e.t > 0 && (!latestResume ||
          (e.at || 0) >= (latestResume.at || 0))) {
        latestRec = r; latestResume = e;
      }
    });
    var memAt = memRec ? (remembered.at || 0) : -1;
    if (memRec && memAt >= (latestResume ? (latestResume.at || 0) : 0))
      return locate(memRec, 'remembered');
    if (latestRec) {
      var finished = latestResume.d &&
        (latestResume.t > latestResume.d - 30 ||
         latestResume.t / latestResume.d > 0.95);
      if (finished) {
        var nxt = nextEpisodeRec(entry, latestRec.item);
        if (nxt) return locate(nxt, 'next-after-finished');
      }
      return locate(latestRec, 'resume');
    }
    if (memRec) return locate(memRec, 'remembered');
    var chosen = null;
    (entry.seasonList || []).forEach(function (sn) {
      if (chosen === null && sn !== 0) chosen = sn; });
    if (chosen === null)
      chosen = (entry.seasonList || [])[0] != null
        ? entry.seasonList[0] : eps[0].season;
    var first = ((entry.seasons && entry.seasons[chosen]) || [])[0] ||
      eps[0];
    return locate(first, 'first');
  }
  function homeFocusRestore(rows, remembered, fallbackRow, fallbackCol) {
    rows = rows || [];
    function clampFallback() {
      if (!rows.length) return { row: 0, col: 0, found: false };
      var r = Math.max(0, Math.min(rows.length - 1, fallbackRow || 0));
      var len = (rows[r].items || []).length;
      var c = len ? Math.max(0, Math.min(len - 1, fallbackCol || 0)) : 0;
      return { row: r, col: c, found: false };
    }
    if (!remembered || (!remembered.key && !remembered.uid))
      return clampFallback();
    function matches(row, it) {
      var key = row.kind === 'continue'
        ? (it.entry && it.entry.key) : it.key;
      var uid = row.kind === 'continue'
        ? itemUid(it.item) : (it.item ? itemUid(it.item) : '');
      return !!((remembered.key && key === remembered.key) ||
                (remembered.uid && uid === remembered.uid));
    }
    function search(rowIdxs) {
      for (var i = 0; i < rowIdxs.length; i++) {
        var row = rows[rowIdxs[i]], items = row.items || [];
        for (var c = 0; c < items.length; c++)
          if (matches(row, items[c]))
            return { row: rowIdxs[i], col: c, found: true };
      }
      return null;
    }
    var sameTitle = [];
    rows.forEach(function (row, i) {
      if (remembered.rowTitle && row.title === remembered.rowTitle)
        sameTitle.push(i);
    });
    if (sameTitle.length) {
      /* the row the user left still exists: restore inside it, or
         keep the clamped coordinates (e.g. watchlist removal) —
         never jump to a different row uninvited */
      return search(sameTitle) || clampFallback();
    }
    /* that row vanished (continue row emptied, watchlist cleared):
       find the same title wherever it now lives */
    return search(rows.map(function (_, i) { return i; })) ||
      clampFallback();
  }

  /* Home-row paging (v1.6.7, interface): a long row (電影/劇集 can
     hold 100+ titles) moved one tile per press, the ff/rw media
     keys did nothing outside the player, and the row title never
     said where in the row the focus was. ff/rw now jump one
     screenful of posters (7 fit across 1920px at 252px pitch),
     left/right still step one, and the focused row title shows
     "col / count" plus the jump hint on long rows. Empty rows
     (a search with no hits) clamp to 0 — the old right-press
     formula produced col -1 and invisible focus. */
  var HOME_ROW_PAGE = 7;
  function homeRowMove(col, count, key) {
    if (!count || count <= 0) return 0;
    var c = Math.max(0, Math.min(count - 1, col || 0));
    if (key === 'left') c -= 1;
    else if (key === 'right') c += 1;
    else if (key === 'rw') c -= HOME_ROW_PAGE;
    else if (key === 'ff') c += HOME_ROW_PAGE;
    return Math.max(0, Math.min(count - 1, c));
  }
  function homeRowPosition(col, count, rowCount) {
    if (!count || count <= 0) return '';
    var c = Math.max(0, Math.min(count - 1, col || 0));
    return (c + 1) + ' / ' + count +
      (count > HOME_ROW_PAGE ? '　快進／快退鍵跳頁' : '') +
      (rowCount > HOME_CHANNEL_PAGE ? '　CH+/CH− 跳行' : '');
  }

  /* Channel-key row paging (v1.10.30, interface): CH+/CH- were
     mapped on both remotes (webOS 33/34, Tizen 427/428, Tizen
     registers ChannelUp/Down) but only the player used them
     (playback speed) — on the home page they were dead keys,
     and with ~64 category rows the D-pad walked one row per
     press (the 分類 menu helps, but browsing down still took
     60+ presses). CH+ now jumps HOME_CHANNEL_PAGE rows down,
     CH- the same up, like channel surfing through the rows;
     empty rows (a fruitless search) are skipped in the jump
     direction and never landed on, the ends clamp to the
     first/last non-empty row, and from the hero/header (row
     -1) CH+ lands inside the rows while CH- stays put. Held
     CH keys repeat (not in REPEAT_ONCE_KEYS), so holding CH+
     pages continuously. Player speed on CH keys is untouched. */
  var HOME_CHANNEL_PAGE = 5;
  function homeChannelJump(counts, row, key) {
    var list = counts || [];
    if (key !== 'speedup' && key !== 'speeddown') return row;
    if (row < 0 && key === 'speeddown') return row;
    var dir = key === 'speedup' ? 1 : -1;
    var target = Math.max(0, Math.min(list.length - 1,
      row + dir * HOME_CHANNEL_PAGE));
    var i;
    for (i = target; i >= 0 && i < list.length; i += dir)
      if (list[i] > 0) return i;
    for (i = target; i >= 0 && i < list.length; i -= dir)
      if (list[i] > 0) return i;
    return row;
  }

  /* Category jump menu (v1.9.5, interface/category): the home
     page is one long stack of rows — 繼續睇/我的片單/最近更新,
     then a row per origin/variety/genre that has titles, then
     劇集/電影/其他影片 — and the only way down was one D-pad
     press per row (probed with a mixed library: 58 category
     rows, ~64 home rows, so reaching 電影 at the bottom took
     60+ presses and 恐怖 sat 45 rows down). Netflix solves this
     with a genre menu; the header now has 分類, opening an
     overlay of every current home row with its title count.
     OK jumps straight to that row. Items keep their original
     row index (empty rows, e.g. a fruitless search, are left
     out without renumbering the rest), up/down stay in their
     column at the top/bottom edge instead of sliding sideways,
     ff/rw page like the folder grid, and the scroll window
     keeps the focused row visible without blank space at the
     end. Row order/titles/counts come from the live home rows,
     so the menu can never offer a row that is not on the page. */
  var CAT_MENU_COLS = 3;
  var CAT_MENU_VISIBLE_ROWS = 9;
  var CAT_MENU_ROW_H = 76;   /* cell 64px + 12px gap, see style.css */
  function categoryMenuItems(rows) {
    var out = [];
    (rows || []).forEach(function (row, i) {
      if (!row || !row.items || !row.items.length) return;
      out.push({ row: i, title: row.title || '',
        count: row.items.length, kind: row.kind || '' });
    });
    return out;
  }
  function categoryMenuMove(index, count, key) {
    if (!count || count <= 0) return 0;
    var i = Math.max(0, Math.min(count - 1, index || 0));
    if (key === 'left') i = Math.max(0, i - 1);
    else if (key === 'right') i = Math.min(count - 1, i + 1);
    else if (key === 'up') i = i >= CAT_MENU_COLS ? i - CAT_MENU_COLS : i;
    else if (key === 'down')
      i = i + CAT_MENU_COLS < count ? i + CAT_MENU_COLS : i;
    else if (key === 'ff')
      i = Math.min(count - 1, i + CAT_MENU_COLS * 3);
    else if (key === 'rw') i = Math.max(0, i - CAT_MENU_COLS * 3);
    /* CH+/CH- jump one visible screen (v1.10.36) */
    else if (key === 'speedup')
      i = Math.min(count - 1,
        i + CAT_MENU_COLS * CAT_MENU_VISIBLE_ROWS);
    else if (key === 'speeddown')
      i = Math.max(0, i - CAT_MENU_COLS * CAT_MENU_VISIBLE_ROWS);
    return i;
  }
  function categoryMenuScrollRow(index, count) {
    if (!count || count <= 0) return 0;
    var i = Math.max(0, Math.min(count - 1, index || 0));
    var totalRows = Math.ceil(count / CAT_MENU_COLS);
    var focusRow = Math.floor(i / CAT_MENU_COLS);
    var maxScroll = Math.max(0, totalRows - CAT_MENU_VISIBLE_ROWS);
    return Math.max(0, Math.min(maxScroll,
      focusRow - Math.floor(CAT_MENU_VISIBLE_ROWS / 2)));
  }

  /* Detail-page D-pad (v1.6.3): the watchlist button was rendered
     on every detail page but no D-pad path could focus it (only
     the blue key / pointer worked; on a movie OK always played),
     and left/right did nothing in the episode list, so a long
     season meant one press per episode. Pure transition helper:
     cur = {type, area, tab, tabCount, ep, epCount}, returns the
     next {area, tab, ep, action, changed}; action is 'play',
     'watchlist', 'season' (tab moved, ep reset) or ''. Areas:
     series = tabs / watchlist (right past the last season tab) /
     eps (left/right jump DETAIL_EP_PAGE episodes); movie = play /
     watchlist side by side. Boundary presses are no-ops with
     changed=false so the caller never re-renders or resets the
     episode position for a press that went nowhere. */
  var DETAIL_EP_PAGE = 10;
  /* Season-tab paging (v1.10.24, interface): ff/rw page every
     other list (home row, category menu, folder grid, episode
     list) but did nothing on the season tabs — a year-season
     show (Running Man 2010-2026 = 17 tabs) meant one right press
     per year. ff/rw now jump DETAIL_TAB_PAGE seasons, clamped,
     ep reset like a single tab step; ff on the last season is a
     no-op and never falls through to the watchlist button
     (right alone steps there). The detail hint names the keys
     only when there are more seasons than one page. */
  var DETAIL_TAB_PAGE = 5;
  var DETAIL_EP_CHANNEL_PAGE = 50;   /* CH jump in episode list */
  var DETAIL_TAB_CHANNEL_PAGE = 10;  /* CH jump across season tabs */
  function detailNav(cur, key) {
    cur = cur || {};
    var tabCount = Math.max(0, cur.tabCount || 0);
    var epCount = Math.max(0, cur.epCount || 0);
    var tab = tabCount
      ? Math.max(0, Math.min(tabCount - 1, cur.tab || 0)) : 0;
    var ep = epCount
      ? Math.max(0, Math.min(epCount - 1, cur.ep || 0)) : 0;
    var area = cur.area;
    function out(nextArea, nextTab, nextEp, action) {
      return { area: nextArea, tab: nextTab, ep: nextEp,
        action: action || '',
        changed: nextArea !== area || nextTab !== tab ||
          nextEp !== ep || !!action };
    }
    if (cur.type !== 'series') {
      if (area !== 'watchlist') area = 'play';
      if (key === 'right' && area === 'play')
        return out('watchlist', tab, ep);
      if (key === 'left' && area === 'watchlist')
        return out('play', tab, ep);
      if (key === 'ok')
        return out(area, tab, ep,
          area === 'watchlist' ? 'watchlist' : 'play');
      return out(area, tab, ep);
    }
    if (area !== 'tabs' && area !== 'watchlist' && area !== 'eps')
      area = epCount ? 'eps' : 'tabs';
    if (area === 'eps' && !epCount) area = 'tabs';
    if (area === 'tabs') {
      if (key === 'ff' || key === 'rw' ||
          key === 'speedup' || key === 'speeddown') {
        var tabStep = (key === 'ff' || key === 'rw')
          ? DETAIL_TAB_PAGE : DETAIL_TAB_CHANNEL_PAGE;
        var jumped = Math.max(0, Math.min(tabCount - 1,
          tab + ((key === 'ff' || key === 'speedup')
            ? tabStep : -tabStep)));
        return jumped === tab ? out(area, tab, ep)
          : out('tabs', jumped, 0, 'season');
      }
      if (key === 'left' && tab > 0) return out('tabs', tab - 1, 0, 'season');
      if (key === 'right') {
        if (tab < tabCount - 1) return out('tabs', tab + 1, 0, 'season');
        return out('watchlist', tab, ep);
      }
      if ((key === 'down' || key === 'ok') && epCount)
        return out('eps', tab, ep);
      return out(area, tab, ep);
    }
    if (area === 'watchlist') {
      if (key === 'left') return out('tabs', Math.max(0, tabCount - 1), ep);
      if (key === 'down' && epCount) return out('eps', tab, ep);
      if (key === 'ok') return out(area, tab, ep, 'watchlist');
      return out(area, tab, ep);
    }
    /* eps */
    if (key === 'up')
      return ep > 0 ? out('eps', tab, ep - 1) : out('tabs', tab, ep);
    if (key === 'down') return out('eps', tab, Math.min(epCount - 1, ep + 1));
    if (key === 'left' || key === 'rw')
      return out('eps', tab, Math.max(0, ep - DETAIL_EP_PAGE));
    if (key === 'right' || key === 'ff')
      return out('eps', tab, Math.min(epCount - 1, ep + DETAIL_EP_PAGE));
    if (key === 'speedup')
      return out('eps', tab,
        Math.min(epCount - 1, ep + DETAIL_EP_CHANNEL_PAGE));
    if (key === 'speeddown')
      return out('eps', tab, Math.max(0, ep - DETAIL_EP_CHANNEL_PAGE));
    if (key === 'ok') return out(area, tab, ep, 'play');
    return out(area, tab, ep);
  }

  /* Digit jump-to-episode (v1.10.18, interface): a long-running
     variety season (Running Man: hundreds of episodes in one
     list) could only be walked +-1 / +-10, so ep 1 -> ep 500
     took 50 right presses and digit keys did nothing on the
     detail page (probed: detailNav digit = unchanged). Typing
     the episode number now buffers digits (max 8, so date
     episodes like 20260111 work too); OK or a short pause
     commits, back cancels only the pending jump, any other key
     cancels and still does its job. Landing is by episode
     number, not list position: an exact hit wins, a missing
     number lands on the next episode present, past the end
     lands on the last one, duplicates land on the first. */
  function episodeJumpIndex(eps, typed) {
    var list = eps || [];
    var want = +typed;
    if (!list.length || !isFinite(want) || want < 0) return -1;
    var lo = 0, hi = list.length;
    while (lo < hi) {
      var mid = (lo + hi) >> 1;
      var ep = list[mid] && +list[mid].episode;
      if (!isFinite(ep) || ep < want) lo = mid + 1; else hi = mid;
    }
    return lo < list.length ? lo : list.length - 1;
  }
  function episodeJumpToast(eps, typed) {
    var idx = episodeJumpIndex(eps, typed);
    if (idx < 0) return '';
    var rec = eps[idx];
    var landed = +rec.episode;
    var label = rec.airDate || ('第 ' + landed + ' 集');
    if (landed === +typed) return label;
    if (+typed > landed)
      return '冇第 ' + typed + ' 集，跳去最後一集（' + label + '）';
    return '冇第 ' + typed + ' 集，跳去' + label;
  }
  function episodeJumpStep(buffer, key) {
    var buf = String(buffer || '');
    if (isDigitKey(key))
      return { buffer: buf.length >= 8 ? buf : buf + key,
        action: '', proceed: false, typed: null };
    if (!buf) return { buffer: '', action: '', proceed: true,
      typed: null };
    if (key === 'ok')
      return { buffer: '', action: 'commit', proceed: false,
        typed: +buf };
    return { buffer: '', action: 'cancel',
      proceed: key !== 'back', typed: null };
  }

  /* Empty folder / search grid (v1.7.2): renderLibrary had no
     empty branch — an empty folder (or a Graph search with no
     hits) rendered a blank grid under the header, the only
     feedback was a toast that vanished after a few seconds, and
     focus sat on a non-existent tile (headerFocus -1), so no
     focus was visible anywhere; pressing down from the header
     dropped focus back into that void. Pure helper: the
     persistent empty-state copy plus which header button takes
     focus (搜尋 after a fruitless search, 重新整理 in a folder;
     header order is 片庫 / [帳戶] / 搜尋 / 重新整理 / 設定). */
  function libraryEmptyState(searchMode, depth, accountCount) {
    var multi = (accountCount || 0) > 1;
    if (searchMode) return {
      title: '搵唔到符合嘅影片',
      hint: '試下改一改關鍵字再搜，或者撳上面「搜尋」重新輸入；' +
        '返回鍵回上一頁。',
      focusIndex: multi ? 2 : 1 };
    return {
      title: '呢度冇影片',
      hint: ((depth || 0) > 1
        ? '呢個資料夾入面冇影片，或者只有非影片檔案。'
        : 'OneDrive 根目錄入面冇影片，或者只有非影片檔案。') +
        '將片放入 OneDrive 之後，撳上面「重新整理」就會出現；' +
        '返回鍵回上一層。',
      focusIndex: multi ? 3 : 2 };
  }

  /* Settings D-pad focus (v1.7.7): the focus list used to be
     [TMDB input].concat(buttons) with fi=1, so settings opened
     with focus on the first account's 移除呢個帳戶 button (one
     stray OK removed the account), the input — visually between
     技術診斷 and 儲存 TMDB Key — was only reachable by pressing
     up from that first button, and every in-place action
     （開／關自動跳片頭、清除…、測試連線、移除帳戶） re-rendered
     with focus reset to that same remove button. Now the focus
     list follows on-screen (DOM) order and this helper picks the
     start: the button just used when re-rendering in place,
     otherwise 新增帳戶 near the top (never a remove/logout/clear
     button, and no scroll jump on open). A removed account's
     button is gone, so it falls back instead of landing on the
     next account's remove button. actions = data-a strings in
     focus order ('' for the input). */
  function settingsStartFocus(actions, want) {
    var list = actions || [];
    if (want && want.indexOf('remove:') !== 0) {
      var at = list.indexOf(want);
      if (at >= 0) return at;
    }
    var add = list.indexOf('addaccount');
    if (add >= 0) return add;
    var back = list.indexOf('back');
    if (back >= 0) return back;
    return 0;
  }

  var api = { VIDEO_EXTS: VIDEO_EXTS,
    NATIVE_FIRST_EXTS: NATIVE_FIRST_EXTS, AUTH_BASE: AUTH_BASE, GRAPH: GRAPH,
    SCOPES: SCOPES, extOf: extOf, isVideo: isVideo, isSubtitle: isSubtitle,
    disguisedExt: disguisedExt, hasVideoFacet: hasVideoFacet,
    containerExt: containerExt, nameLooksLikeRip: nameLooksLikeRip,
    LIBRARY_CACHE_VERSION: LIBRARY_CACHE_VERSION,
    cacheNeedsRescan: cacheNeedsRescan,
    baseName: baseName, fmtSize: fmtSize, fmtDate: fmtDate, fmtTime: fmtTime,
    sortItems: sortItems, titleCompare: titleCompare,
    pathCompare: pathCompare, visibleItems: visibleItems, findSidecar: findSidecar,
    sidecarScore: sidecarScore,
    sidecarFolderBonus: sidecarFolderBonus,
    subtitlesEnabled: subtitlesEnabled,
    subtitleToggle: subtitleToggle, bufferingState: bufferingState,
    srtToVtt: srtToVtt, assToVtt: assToVtt, samiToVtt: samiToVtt,
    microDvdToVtt: microDvdToVtt, ttmlToVtt: ttmlToVtt,
    sbvToVtt: sbvToVtt, subtitleToVtt: subtitleToVtt,
    SUB_EXTS: SUB_EXTS,
    decodeSubtitleBytes: decodeSubtitleBytes,
    resumeDecision: resumeDecision, pruneResume: pruneResume,
    sanitizeResumeStore: sanitizeResumeStore,
    watchedState: watchedState, entryWatchInfo: entryWatchInfo,
    nextResumeEntry: nextResumeEntry,
    gridMove: gridMove, GRID_CHANNEL_ROWS: GRID_CHANNEL_ROWS,
    formEncode: formEncode, pollOutcome: pollOutcome,
    thumbUrl: thumbUrl, searchQueryUrl: searchQueryUrl, childrenUrl: childrenUrl,
    parseFilename: parseFilename, cleanTitle: cleanTitle,
    parseFilenameCacheSize: parseFilenameCacheSize,
    clearParseFilenameCache: clearParseFilenameCache,
    PARSE_FILENAME_CACHE_MAX: PARSE_FILENAME_CACHE_MAX,
    editionLabelIn: editionLabelIn,
    normalizeTitle: normalizeTitle, groupLibrary: groupLibrary,
    parseTvMaze: parseTvMaze, parseItunes: parseItunes, stripHtml: stripHtml,
    cnNumber: cnNumber, titleHue: titleHue, folderSignal: folderSignal,
    traverseDrive: traverseDrive, SCAN_CONCURRENCY: SCAN_CONCURRENCY,
    seasonFromText: seasonFromText, titleSimilarity: titleSimilarity,
    pickTmdbMatch: pickTmdbMatch, pickTmdbMatchDiag: pickTmdbMatchDiag,
    tokenSimilarity: tokenSimilarity, titleChunks: titleChunks,
    searchTitles: searchTitles, parseTmdb: parseTmdb,
    parseTmdbSeason: parseTmdbSeason, mergeEpisodeMeta: mergeEpisodeMeta,
    parseWikipedia: parseWikipedia, wikipediaUrl: wikipediaUrl,
    tmdbImage: tmdbImage, extractTmdbKey: extractTmdbKey,
    isTmdbKeyFileName: isTmdbKeyFileName,
    shouldImportKeyFile: shouldImportKeyFile,
    entryThumb: entryThumb, posterFor: posterFor,
    episodeStill: episodeStill, cleanDisplayTitle: cleanDisplayTitle,
    cleanDisplayTitleCacheSize: cleanDisplayTitleCacheSize,
    clearCleanTitleCache: clearCleanTitleCache,
    CLEAN_TITLE_CACHE_MAX: CLEAN_TITLE_CACHE_MAX,
    displayTitles: displayTitles, titlesSimilar: titlesSimilar,
    metaCacheKey: metaCacheKey, shouldRefetchMeta: shouldRefetchMeta,
    isTransientMetaStatus: isTransientMetaStatus,
    metaNotFoundExpired: metaNotFoundExpired,
    metaMissCacheable: metaMissCacheable,
    META_NOT_FOUND_TTL_MS: META_NOT_FOUND_TTL_MS,
    compactItem: compactItem, mergeDelta: mergeDelta,
    sanitizeLibraryCache: sanitizeLibraryCache,
    libraryDeltaKey: libraryDeltaKey, itemFingerprint: itemFingerprint,
    tmdbSearchVariants: tmdbSearchVariants,
    annotateParent: annotateParent, formatPlayerTitle: formatPlayerTitle,
    isYearText: isYearText, isWeakTitle: isWeakTitle,
    isYearSeason: isYearSeason, tmdbSeasonFor: tmdbSeasonFor,
    itemUid: itemUid, tagAccountItems: tagAccountItems,
    accountIdFor: accountIdFor, upsertAccount: upsertAccount,
    removeAccount: removeAccount, migrateLegacyAccount: migrateLegacyAccount,
    mergeAccountLibraries: mergeAccountLibraries, findResume: findResume,
    nextEpisodeRec: nextEpisodeRec,
    hasEpisodeStructure: hasEpisodeStructure,
    tmdbKindForEntry: tmdbKindForEntry,
    isValidTmdbResult: isValidTmdbResult,
    metaMatchesEntry: metaMatchesEntry,
    validateWikipediaMeta: validateWikipediaMeta,
    parseStoredAccounts: parseStoredAccounts,
    recoverAccountsFromDump: recoverAccountsFromDump,
    mergeRecoveredAccounts: mergeRecoveredAccounts,
    legacyAccountKeys: legacyAccountKeys,
    verifyAccountsPersisted: verifyAccountsPersisted,
    accountDiagText: accountDiagText,
    introKeyFor: introKeyFor, shouldShowSkipIntro: shouldShowSkipIntro,
    introSkipTarget: introSkipTarget,
    introLearnCandidate: introLearnCandidate,
    skipIntroPlan: skipIntroPlan,
    noNextEpisodeToast: noNextEpisodeToast,
    autoNextEnabled: autoNextEnabled,
    nextEpisodeAction: nextEpisodeAction,
    nativeReturnDecision: nativeReturnDecision,
    codecHints: codecHints, playbackPlan: playbackPlan,
    nativeEstimatedPosition: nativeEstimatedPosition,
    nativeReturnOvershoot: nativeReturnOvershoot,
    nativeReturnSavePosition: nativeReturnSavePosition,
    NATIVE_RETURN_OVERSHOOT_SEC: NATIVE_RETURN_OVERSHOOT_SEC,
    playbackRecovery: playbackRecovery,
    recoveryProgress: recoveryProgress,
    createPlayerSession: createPlayerSession,
    stallDecision: stallDecision,
    STALL_RECOVER_MS: STALL_RECOVER_MS,
    STALL_START_MS: STALL_START_MS,
    STALL_READY_MS: STALL_READY_MS,
    nextEpisodeCard: nextEpisodeCard,
    SEEK_COALESCE_MS: SEEK_COALESCE_MS,
    SEEK_END_MARGIN_SEC: SEEK_END_MARGIN_SEC,
    seekClampTarget: seekClampTarget,
    isDigitKey: isDigitKey, percentSeekTarget: percentSeekTarget,
    keyRepeatSuppressed: keyRepeatSuppressed,
    PLAYBACK_SPEEDS: PLAYBACK_SPEEDS,
    normalizePlaybackSpeed: normalizePlaybackSpeed,
    nextPlaybackSpeed: nextPlaybackSpeed, speedLabel: speedLabel,
    playbackInfoLine: playbackInfoLine,
    createSeekAccumulator: createSeekAccumulator,
    seekOsdText: seekOsdText,
    seekNextInteraction: seekNextInteraction,
    nextCardKeyAction: nextCardKeyAction,
    nativeKeyAction: nativeKeyAction,
    nativeStopDecision: nativeStopDecision,
    shouldSaveNativePosition: shouldSaveNativePosition,
    episodeMetaKey: episodeMetaKey, seasonLabel: seasonLabel,
    seasonSortKey: seasonSortKey,
    seasonCountLabel: seasonCountLabel, classifyEntry: classifyEntry,
    categoryRows: categoryRows,
    recentEntries: recentEntries, RECENT_ROW_MAX: RECENT_ROW_MAX,
    cachedJsonStore: cachedJsonStore,
    formatCrashDiag: formatCrashDiag,
    crashToastDecision: crashToastDecision,
    entryIndexByItemUid: entryIndexByItemUid,
    createCoalescer: createCoalescer,
    createDeferredWriter: createDeferredWriter,
    META_WRITE_WINDOW_MS: META_WRITE_WINDOW_MS,
    META_WRITE_MAX_MS: META_WRITE_MAX_MS,
    HOME_RENDER_WINDOW_MS: HOME_RENDER_WINDOW_MS,
    FOCUS_WRITE_WINDOW_MS: FOCUS_WRITE_WINDOW_MS,
    FOCUS_WRITE_MAX_MS: FOCUS_WRITE_MAX_MS,
    HOME_RENDER_MAX_MS: HOME_RENDER_MAX_MS,
    createSingleFlight: createSingleFlight, retryDelayMs: retryDelayMs,
    fetchWithTimeout: fetchWithTimeout,
    collectGraphPages: collectGraphPages,
    GRAPH_MAX_PAGES: GRAPH_MAX_PAGES,
    FETCH_TIMEOUT_AUTH_MS: FETCH_TIMEOUT_AUTH_MS,
    FETCH_TIMEOUT_GRAPH_MS: FETCH_TIMEOUT_GRAPH_MS,
    FETCH_TIMEOUT_META_MS: FETCH_TIMEOUT_META_MS,
    FETCH_TIMEOUT_FILE_MS: FETCH_TIMEOUT_FILE_MS,
    homeFocusKey: homeFocusKey, focusChange: focusChange,
    homeRowMove: homeRowMove, homeRowPosition: homeRowPosition,
    HOME_ROW_PAGE: HOME_ROW_PAGE,
    homeChannelJump: homeChannelJump,
    HOME_CHANNEL_PAGE: HOME_CHANNEL_PAGE,
    categoryMenuItems: categoryMenuItems,
    categoryMenuMove: categoryMenuMove,
    categoryMenuScrollRow: categoryMenuScrollRow,
    CAT_MENU_COLS: CAT_MENU_COLS,
    CAT_MENU_VISIBLE_ROWS: CAT_MENU_VISIBLE_ROWS,
    CAT_MENU_ROW_H: CAT_MENU_ROW_H,
    posterHydrateRanges: posterHydrateRanges,
    gridThumbRange: gridThumbRange,
    GRID_THUMB_ROWS_BEHIND: GRID_THUMB_ROWS_BEHIND,
    GRID_THUMB_ROWS_AHEAD: GRID_THUMB_ROWS_AHEAD,
    episodeStillRange: episodeStillRange,
    EP_STILL_BEHIND: EP_STILL_BEHIND, EP_STILL_AHEAD: EP_STILL_AHEAD,
    POSTER_COLS_AHEAD: POSTER_COLS_AHEAD,
    pruneFocusMemory: pruneFocusMemory,
    detailStartFocus: detailStartFocus,
    detailNav: detailNav, DETAIL_EP_PAGE: DETAIL_EP_PAGE,
    DETAIL_TAB_PAGE: DETAIL_TAB_PAGE,
    DETAIL_EP_CHANNEL_PAGE: DETAIL_EP_CHANNEL_PAGE,
    DETAIL_TAB_CHANNEL_PAGE: DETAIL_TAB_CHANNEL_PAGE,
    episodeJumpIndex: episodeJumpIndex,
    episodeJumpToast: episodeJumpToast,
    episodeJumpStep: episodeJumpStep,
    libraryEmptyState: libraryEmptyState,
    settingsStartFocus: settingsStartFocus,
    homeFocusRestore: homeFocusRestore,
    normalizeWatchlist: normalizeWatchlist,
    isInWatchlist: isInWatchlist, toggleWatchlist: toggleWatchlist,
    watchlistEntries: watchlistEntries,
    normalizeSearchText: normalizeSearchText,
    episodeSearchFields: episodeSearchFields,
    searchEpisodeYears: searchEpisodeYears,
    isEpisodeMarkerToken: isEpisodeMarkerToken,
    searchLibrary: searchLibrary,
    META_CACHE_V: META_CACHE_V };
  if (typeof module !== 'undefined' && module.exports) { module.exports = api; }
  global.ODTV = api;
  if (typeof document === 'undefined') return;

  /* ---------- TV app ---------- */
  var root = document.getElementById('app');
  var toastEl = document.getElementById('toast');
  var state = {
    screen: 'boot', clientId: localStorage.getItem(LS.clientId) || DEFAULT_CLIENT_ID,
    accounts: loadAccounts(), folderAccountId: '', loginAdd: false,
    stack: [],            /* [{id:null|folderId, name}] */
    items: [], siblings: [], focus: 0, headerFocus: -1, /* -1 = grid */
    pollTimer: null, player: null, searchMode: false,
    playerSession: createPlayerSession(),
    view: 'home', library: null, allVideos: [], subtitles: [], itemById: {},
    homeRows: [], homeRow: 0, homeCol: 0, homeArea: 'hero', homeHero: null, detail: null, detailSeason: 1,
    detailArea: 'eps', detailEp: 0, detailTab: 0, returnTo: 'home',
    searchReturn: 'home', homeSearch: '', metaQueue: [], metaBusy: 0, scanned: false,
    homeFocusMem: null, watchInfoCache: null,
    catMenuOpen: false, catMenuIndex: 0,
    catMenuItems: [],
    tmdbKey: localStorage.getItem(LS.tmdbKey) || '',
    syncStatus: '', libraryCacheError: false, deltaLink: ''
  };
  var COLS = 5, TILE_W = 352, TILE_H = 272;

  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;' }[c];
    });
  }
  var toastTimer = null;
  function toast(msg, ms) {
    toastEl.textContent = msg;
    toastEl.classList.remove('hidden');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { toastEl.classList.add('hidden'); }, ms || 4200);
  }
  /* v1.10.39: surface uncaught errors instead of freezing
     silently; record the (secret-masked) message for the
     settings diagnostics so Adams can photograph it. Resource
     load failures (broken poster <img>) also fire window error
     with no message/error — those are not app faults, skip. */
  var lastCrashToast = null;
  function reportCrash(err) {
    var d = new Date();
    var pad = function (x) { return (x < 10 ? '0' : '') + x; };
    var when = d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' +
      pad(d.getDate()) + ' ' + pad(d.getHours()) + ':' +
      pad(d.getMinutes());
    var diag = formatCrashDiag(err, when);
    try { localStorage.setItem(LS.lastCrash, diag); } catch (e) {}
    var decision = crashToastDecision(lastCrashToast, diag, Date.now());
    lastCrashToast = decision.next;
    if (decision.show)
      toast('app 出咗少少問題，已記錄喺設定嘅技術診斷；' +
        '如畫面卡住，撳返回再試', 6000);
  }
  window.addEventListener('error', function (e) {
    if (!e || (!e.message && !e.error)) return;
    reportCrash(e.error || e.message);
  });
  window.addEventListener('unhandledrejection', function (e) {
    reportCrash(e && e.reason);
  });
  var resumeJson = cachedJsonStore(localStorage, LS.resume, sanitizeResumeStore);
  function resumeStore() { return resumeJson.get(); }
  var watchlistJson = cachedJsonStore(localStorage, LS.watchlist);
  function watchlistStore() {
    return normalizeWatchlist(watchlistJson.get());
  }
  function toggleWatchlistEntry(entry) {
    if (!entry || !entry.key) return;
    var r = toggleWatchlist(watchlistStore(), entry.key, Date.now());
    watchlistJson.set(r.store);
    var meta = metaFor(entry) || {};
    toast(r.added ? '已加入我的片單：' + displayTitles(entry, meta).title
                  : '已由我的片單移除：' + displayTitles(entry, meta).title,
          3500);
    return r.added;
  }
  function saveResume(id, t, d) {
    var s = resumeStore();
    var next = nextResumeEntry(s[id], t, d, Date.now());
    if (next) s[id] = next; else delete s[id];
    /* cap raised 300 -> 2000 (v1.9.0): done ticks for a long-running
       variety show alone can pass 300 episodes; entries are tiny */
    resumeJson.set(pruneResume(s, 2000));
  }
  var detailFocusJson = cachedJsonStore(localStorage, LS.detailFocus);
  /* v1.9.4: coalesce the disk write (see FOCUS_WRITE_* above);
     memory updates instantly, prune runs once at flush, not per
     keypress. immediate=true when playback starts so a kill
     mid-episode still reopens on that episode. */
  var focusWrite = createDeferredWriter(
    FOCUS_WRITE_WINDOW_MS, FOCUS_WRITE_MAX_MS);
  var focusWriteTimer = null;
  function flushDetailFocus() {
    clearTimeout(focusWriteTimer); focusWriteTimer = null;
    if (focusWrite.flush())
      detailFocusJson.set(pruneFocusMemory(detailFocusJson.get(), 200));
  }
  function rememberDetailFocus(entry, rec, immediate) {
    if (!entry || !entry.key || !rec || !rec.item) return;
    var s = detailFocusJson.get();
    s[entry.key] = { itemUid: itemUid(rec.item), season: rec.season,
                     at: Date.now() };
    if (immediate) { focusWrite.mark(Date.now()); flushDetailFocus(); return; }
    clearTimeout(focusWriteTimer);
    focusWriteTimer = setTimeout(flushDetailFocus,
      focusWrite.mark(Date.now()));
  }
  document.addEventListener('pagehide', flushDetailFocus);
  document.addEventListener('visibilitychange', function () {
    if (document.hidden) flushDetailFocus();
  });
  function rememberCurrentDetailFocus() {
    var e = state.detail;
    if (!e || e.type !== 'series') return;
    rememberDetailFocus(e,
      (e.seasons[state.detailSeason] || [])[state.detailEp]);
  }

  /* ----- accounts (multi-login; token per account in localStorage) ----- */
  function storageDump() {
    var dump = {};
    try {
      for (var i = 0; i < localStorage.length; i++) {
        var k = localStorage.key(i);
        if (!k) continue;
        /* skip large library/meta/resume blobs: only account-ish
           keys (and the legacy library cache) are ever read */
        if (k !== LS.library &&
            (k.indexOf(LS.libraryPrefix) === 0 || k === LS.meta ||
             k === LS.resume)) continue;
        dump[k] = localStorage.getItem(k);
      }
    } catch (e) {}
    return dump;
  }
  function persistAccounts(list) {
    try {
      localStorage.setItem(LS.accounts, JSON.stringify(
        (list || []).map(function (a) {
          return { id: a.id, name: a.name, refresh: a.refresh };
        })));
    } catch (e) { return false; }
    return verifyAccountsPersisted(
      localStorage.getItem(LS.accounts), list || []);
  }
  function clearLegacyAccountKeys() {
    legacyAccountKeys(storageDump()).forEach(function (k) {
      try { localStorage.removeItem(k); } catch (e) {}
    });
  }
  /* Recover accounts from EVERY old storage format, merge with the
     new format, persist + read-back verify, and only then delete
     legacy keys. If verification fails the legacy data stays, so a
     failed migration can never strand Adams at a login screen. */
  function loadAccounts() {
    var dump = storageDump();
    var current = parseStoredAccounts(dump[LS.accounts]);
    var list = recoverAccountsFromDump(dump);
    var legacyKeys = legacyAccountKeys(dump);
    var verified = false;
    if (list.length) {
      verified = persistAccounts(list);
      if (verified) {
        var legacyCache = dump[LS.library];
        if (legacyCache &&
            !localStorage.getItem(LS.libraryPrefix + list[0].id)) {
          try {
            localStorage.setItem(
              LS.libraryPrefix + list[0].id, legacyCache);
            if (localStorage.getItem(LS.libraryPrefix + list[0].id))
              localStorage.removeItem(LS.library);
          } catch (e) {}
        }
        clearLegacyAccountKeys();
      }
    }
    loadAccounts.diag = { total: list.length,
      current: current.length,
      legacy: Math.max(0, list.length - current.length),
      legacyKeys: legacyKeys.length, verified: verified };
    return list.map(function (a) {
      return { id: a.id, name: a.name || '', refresh: a.refresh,
        accessToken: '', tokenExp: 0, videos: [], subtitles: [],
        keyFile: null, deltaLink: '', scanned: false, error: '' };
    });
  }
  function saveAccounts() {
    var ok = persistAccounts(state.accounts);
    /* boot already merged every legacy token into state.accounts,
       so clearing legacy keys here (incl. logout/remove) cannot
       lose an account — and stops a logged-out account resurrecting */
    if (ok) clearLegacyAccountKeys();
    return ok;
  }
  function accountById(id) {
    var found = null;
    state.accounts.forEach(function (a) { if (a.id === id) found = a; });
    return found;
  }
  function primaryAccount() { return state.accounts[0] || null; }
  function accountForItem(item) {
    return (item && accountById(item._accountId)) || primaryAccount();
  }

  /* ----- auth ----- */
  function timedFetch(url, opts, ms) {
    return fetchWithTimeout(function (u, o) { return fetch(u, o); },
      url, opts, ms,
      typeof AbortController !== 'undefined' ? AbortController : null);
  }
  function postForm(url, obj) {
    return timedFetch(url, { method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: formEncode(obj) }, FETCH_TIMEOUT_AUTH_MS).then(function (r) {
        return r.json().catch(function () { return {}; })
          .then(function (j) { return { status: r.status, body: j }; });
      });
  }
  function acceptToken(acct, tok) {
    acct.accessToken = tok.access_token;
    acct.tokenExp = Date.now() + ((tok.expires_in || 3600) - 120) * 1000;
    if (tok.refresh_token) {
      acct.refresh = tok.refresh_token;
      if (accountById(acct.id) === acct) saveAccounts();
    }
  }
  var refreshFlight = createSingleFlight();
  function refreshAccess(acct) {
    acct = acct || primaryAccount();
    if (!acct || !acct.refresh || !state.clientId)
      return Promise.reject(new Error('no-refresh'));
    /* one in-flight refresh per account: parallel scans / delta /
       playback refetch sharing an expired token must not race
       rotating refresh tokens against each other */
    return refreshFlight.run(acct.id || acct.name || 'primary', function () {
      return refreshAccessOnce(acct);
    });
  }
  function refreshAccessOnce(acct) {
    return postForm(AUTH_BASE + '/token', {
      client_id: state.clientId, grant_type: 'refresh_token',
      refresh_token: acct.refresh, scope: SCOPES
    }).then(function (res) {
      if (res.status === 200 && res.body.access_token) {
        acceptToken(acct, res.body); return acct.accessToken;
      }
      acct.error = '登入已失效';
      throw new Error('refresh-failed');
    });
  }
  function ensureToken(acct) {
    acct = acct || primaryAccount();
    if (!acct) return Promise.reject(new Error('no-refresh'));
    if (acct.accessToken && Date.now() < acct.tokenExp)
      return Promise.resolve(acct.accessToken);
    return refreshAccess(acct);
  }
  function graphGet(url, acct) {
    acct = acct || primaryAccount();
    var retried401 = false;
    function attempt(n) {
      return ensureToken(acct).then(function (tok) {
        return timedFetch(url, { headers: { Authorization: 'Bearer ' + tok } },
          FETCH_TIMEOUT_GRAPH_MS);
      }).then(function (r) {
        if (r.status === 401 && !retried401) {  /* token revoked early */
          retried401 = true;
          acct.accessToken = '';
          return refreshAccess(acct).then(function () { return attempt(n); });
        }
        var delay = retryDelayMs(r.status,
          r.headers && r.headers.get && r.headers.get('Retry-After'), n);
        if (delay != null) {
          /* throttled / transient: wait (Retry-After honoured, capped)
             and retry instead of failing the whole scan */
          return new Promise(function (res) { setTimeout(res, delay); })
            .then(function () { return attempt(n + 1); });
        }
        return r;
      });
    }
    return attempt(0).then(function (r) {
      return r.json().catch(function () { return {}; }).then(function (j) {
        if (!r.ok) throw new Error((j.error && j.error.message) || ('HTTP ' + r.status));
        return j;
      });
    });
  }
  function fetchAll(url, cap, acct) {
    /* v1.8.6: shared pagination guard (cycle/page bound) */
    return collectGraphPages(function (u) { return graphGet(u, acct); },
      url, { maxItems: cap || 2000 }).then(function (r) {
        return r.items;
      });
  }

  /* ----- screens ----- */
  function showSetup(prefillMsg) {
    state.screen = 'setup';
    root.innerHTML =
      '<div class="screen"><h1>OneDrive 片庫 — 首次設定</h1>' +
      '<div class="sub">電視要經 Microsoft 官方登入先讀到你嘅 OneDrive。' +
      'Client ID 已內置（Microsoft Graph 官方工具），唔使登記任何嘢，' +
      '直接撳「儲存並登入」就得。<br>' +
      '之後登入只係喺手機入一組代碼批准，<b>電視同呢度都唔會問你密碼</b>。</div>' +
      '<div class="card"><div class="sub" style="margin:0">Client ID（應用程式識別碼）</div>' +
      '<input id="cid" type="text" autocomplete="off" placeholder="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx" value="' +
      esc(state.clientId) + '">' +
      (prefillMsg ? '<div class="sub err">' + esc(prefillMsg) + '</div>' : '') +
      '<div><span class="btn" id="btn-save">儲存並登入</span></div>' +
      '<div class="sub">遙控器：撳輸入框會彈出螢幕鍵盤，用 Magic Remote ' +
      '指標逐字入就得，入一次以後唔使再入。</div>' +
      '</div></div>';
    wireSetup();
  }
  function wireSetup() {
    var input = document.getElementById('cid');
    var btn = document.getElementById('btn-save');
    var focusables = [input, btn], fi = 0;
    function paint() {
      focusables.forEach(function (el, i) {
        el.classList.toggle('focus', i === fi);
      });
    }
    paint();
    state.keyHandler = function (key) {
      if (key === 'down' || key === 'right') fi = Math.min(1, fi + 1);
      else if (key === 'up' || key === 'left') fi = Math.max(0, fi - 1);
      else if (key === 'ok') {
        if (fi === 0) input.focus();
        else saveClientId(input.value);
        return;
      } else return;
      paint();
    };
    btn.onclick = function () { saveClientId(input.value); };
    input.onclick = function () { fi = 0; paint(); };
  }
  function saveClientId(v) {
    v = String(v || '').trim();
    if (!/^[0-9a-fA-F-]{30,40}$/.test(v)) {
      toast('Client ID 格式唔啱，應該係一組 xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx');
      return;
    }
    state.clientId = v;
    localStorage.setItem(LS.clientId, v);
    startDeviceLogin();
  }

  function loginCancel() {
    stopPoll();
    if (state.accounts.length && state.scanned) renderHome();
    else if (state.accounts.length) scanAndShowHome();
    else showSetup();
  }
  function startDeviceLogin(addMode) {
    state.loginAdd = !!addMode;
    state.screen = 'login';
    root.innerHTML = '<div class="screen"><h1>' +
      (addMode ? '新增 OneDrive 帳戶' : '登入 OneDrive') + '</h1>' +
      '<div id="status">向 Microsoft 攞登入代碼中…</div></div>';
    postForm(AUTH_BASE + '/devicecode', { client_id: state.clientId, scope: SCOPES })
      .then(function (res) {
        if (res.status !== 200 || !res.body.user_code) {
          var d = (res.body && res.body.error_description) || ('HTTP ' + res.status);
          showSetup('攞唔到登入代碼：' + d +
            '（多數係 Client ID 打錯，或者登記時未開「允許公用用戶端流程」。）');
          return;
        }
        var dc = res.body;
        root.innerHTML =
          '<div class="screen"><h1>' +
          (state.loginAdd ? '新增 OneDrive 帳戶' : '登入 OneDrive') + '</h1>' +
          '<div class="card"><div class="sub" style="margin:0">1. 用手機或電腦開 ' +
          '<b>microsoft.com/devicelogin</b><br>2. 輸入下面代碼<br>' +
          '3. 用要加入嗰個 Microsoft 帳戶登入並批准' +
          (state.loginAdd
            ? '（已登入嘅帳戶唔受影響，片庫會合併顯示）' : '') + '</div>' +
          '<div class="bigcode">' + esc(dc.user_code) + '</div>' +
          '<div class="sub" id="login-wait">等你批准中…（代碼約 15 分鐘內有效）</div>' +
          '<div><span class="btn" id="btn-cancel">取消</span></div></div></div>';
        document.getElementById('btn-cancel').onclick = loginCancel;
        state.keyHandler = function (key) {
          if (key === 'ok' || key === 'back') loginCancel();
        };
        pollToken(dc.device_code, Math.max(5, dc.interval || 5) * 1000,
                  Date.now() + (dc.expires_in || 900) * 1000);
      })
      .catch(function () {
        showSetup('連唔到 Microsoft，請檢查電視網絡再試。');
      });
  }
  function stopPoll() { if (state.pollTimer) clearTimeout(state.pollTimer); state.pollTimer = null; }
  function pollToken(deviceCode, intervalMs, deadline) {
    stopPoll();
    state.pollTimer = setTimeout(function () {
      if (Date.now() > deadline) { startDeviceLogin(); return; }
      postForm(AUTH_BASE + '/token', {
        client_id: state.clientId, grant_type: 'urn:ietf:params:oauth:grant-type:device_code',
        device_code: deviceCode
      }).then(function (res) {
        var out = pollOutcome(res.status, res.body);
        if (out.type === 'ok') {
          var fresh = { id: '', name: '', refresh: '', accessToken: '',
            tokenExp: 0, videos: [], subtitles: [], keyFile: null,
            deltaLink: '', scanned: false, error: '' };
          acceptToken(fresh, out.token);
          graphGet(GRAPH + '/me?$select=displayName,userPrincipalName', fresh)
            .then(function (me) {
              fresh.name = me.userPrincipalName || me.displayName || '';
            }).catch(function () {})
            .then(function () {
              if (!fresh.name)
                fresh.name = '帳戶 ' + (state.accounts.length + 1);
              var merged = upsertAccount(state.accounts, fresh);
              var rec = null;
              merged.forEach(function (a) {
                if (a.name.toLowerCase() === fresh.name.toLowerCase()) rec = a;
              });
              var existing = rec && accountById(rec.id);
              if (existing) {
                existing.name = rec.name; existing.refresh = rec.refresh;
                existing.accessToken = fresh.accessToken;
                existing.tokenExp = fresh.tokenExp; existing.error = '';
                fresh = existing;
              } else {
                fresh.id = rec.id;
                state.accounts.push(fresh);
              }
              saveAccounts();
              toast('已加入帳戶：' + fresh.name, 5000);
              scanAndShowHome();
            });
        } else if (out.type === 'pending') {
          pollToken(deviceCode, intervalMs, deadline);
        } else if (out.type === 'slow_down') {
          pollToken(deviceCode, intervalMs + 5000, deadline);
        } else if (out.type === 'expired') {
          toast('代碼過期，重新攞一組新嘅'); startDeviceLogin();
        } else if (out.type === 'declined') {
          if (state.accounts.length) {
            toast('已取消新增帳戶', 4000); loginCancel();
          } else showSetup('你取消咗批准。想再試就再撳「儲存並登入」。');
        } else if (state.accounts.length) {
          toast('登入失敗：' + (out.description || out.error), 6000);
          loginCancel();
        } else {
          showSetup('登入失敗：' + (out.description || out.error));
        }
      }).catch(function () { pollToken(deviceCode, intervalMs + 3000, deadline); });
    }, intervalMs);
  }

  /* ----- metadata (TVMaze / iTunes, no API key, cached, lazy) ----- */
  var metaJson = cachedJsonStore(localStorage, LS.meta);
  function metaCache() { return metaJson.get(); }
  function metaFor(entry) {
    var cached = metaCache()[metaCacheKey(entry.key, !!state.tmdbKey)] || null;
    /* wrong-kind cached meta is invisible (and refetched via
       queueMeta), never shown or used for classification */
    if (cached && !metaMatchesEntry(entry, cached)) return null;
    return cached;
  }
  function rawMetaFor(entry) {
    return metaCache()[metaCacheKey(entry.key, !!state.tmdbKey)] || null;
  }
  /* v1.7.1: coalesce meta-cache disk writes (see
     createDeferredWriter). saveMeta updates memory instantly, so
     posters/classification never wait; the ~0.5MB stringify +
     localStorage write happens once per quiet window, on queue
     drain, and when the app is hidden/closed. */
  var metaWrite = createDeferredWriter(
    META_WRITE_WINDOW_MS, META_WRITE_MAX_MS);
  var metaWriteTimer = null;
  function flushMetaCache() {
    clearTimeout(metaWriteTimer); metaWriteTimer = null;
    if (metaWrite.flush()) metaJson.set(metaCache());
  }
  function scheduleMetaFlush() {
    clearTimeout(metaWriteTimer);
    metaWriteTimer = setTimeout(flushMetaCache, metaWrite.mark(Date.now()));
  }
  document.addEventListener('pagehide', flushMetaCache);
  document.addEventListener('visibilitychange', function () {
    if (document.hidden) flushMetaCache();
  });
  function clearMetaCache() {
    /* cancel any owed write first: a late flush would rewrite the
       just-cleared cache back into localStorage */
    clearTimeout(metaWriteTimer); metaWriteTimer = null;
    metaWrite.cancel();
    metaJson.clear();
    state.metaQueue = [];
  }
  function saveMeta(entry, meta) {
    var c = metaCache();
    if (meta) meta.cacheV = META_CACHE_V;
    c[metaCacheKey(entry.key, !!state.tmdbKey)] = meta;
    var keys = Object.keys(c);
    if (keys.length > 400) keys.slice(0, keys.length - 400)
      .forEach(function (k) { delete c[k]; });
    scheduleMetaFlush();
  }
  function queueMeta(entry) {
    if (!entry) return;
    var cached = rawMetaFor(entry);
    if (cached && !shouldRefetchMeta(cached, !!state.tmdbKey, entry)) return;
    if (state.metaQueue.some(function (e) { return e.key === entry.key; })) return;
    state.metaQueue.push(entry);
    pumpMeta();
  }
  function pumpMeta() {
    while (state.metaBusy < 3 && state.metaQueue.length) {
      var entry = state.metaQueue.shift();
      state.metaBusy++;
      var health = {};
      fetchMeta(entry, health).then(function (meta) {
        state.metaBusy--;
        if (meta) { saveMeta(entry, meta); applyMeta(entry, meta); }
        /* v1.9.3: only a genuine miss is cached; a transient
           failure leaves no cache entry, so the title retries */
        else if (metaMissCacheable(health))
          saveMeta(entry, { notFound: true, at: Date.now(),
            tmdbTried: !!state.tmdbKey });
        pumpMeta();
        /* queue drained: persist now instead of waiting out the
           quiet window, so a finished scan is fully cached */
        if (!state.metaQueue.length && !state.metaBusy) flushMetaCache();
      }).catch(function () {
        state.metaBusy--;
        /* offline/CORS: keep placeholder, retry next launch (no cache) */
        pumpMeta();
        if (!state.metaQueue.length && !state.metaBusy) flushMetaCache();
      });
    }
  }
  function fetchJson(url, headers, health) {
    return timedFetch(url, headers ? { headers: headers } : undefined,
        FETCH_TIMEOUT_META_MS)
      .then(function (r) {
        if (!r.ok && health && isTransientMetaStatus(r.status))
          health.transient = true;
        return r.ok ? r.json() : null;
      })
      .catch(function () {
        if (health) health.transient = true;
        return null;
      });
  }
  /* TMDB v3 key goes in the query; a v4 read-access token (JWT) as Bearer.
     The key lives only in TV localStorage and is never logged. */
  function tmdbGetDiag(path, params, health) {
    var key = state.tmdbKey;
    var qs = Object.keys(params || {}).map(function (k) {
      return k + '=' + encodeURIComponent(params[k]);
    });
    var headers = null;
    if (key.split('.').length === 3 && key.length > 60)
      headers = { Authorization: 'Bearer ' + key };
    else qs.push('api_key=' + encodeURIComponent(key));
    return timedFetch('https://api.themoviedb.org/3/' + path +
        (qs.length ? '?' + qs.join('&') : ''),
        headers ? { headers: headers } : undefined,
        FETCH_TIMEOUT_META_MS)
      .then(function (r) {
        if (health && isTransientMetaStatus(r.status))
          health.transient = true;
        return r.json().catch(function () { return null; })
          .then(function (j) {
            return { status: r.status, data: r.ok ? j : null };
          });
      }).catch(function () {
        if (health) health.transient = true;
        return { status: 0, data: null };
      });
  }
  function tmdbGet(path, params, health) {
    return tmdbGetDiag(path, params, health)
      .then(function (r) { return r.data; });
  }
  function setTmdbDiag(msg) {
    try { localStorage.setItem(LS.tmdbDiag, msg); } catch (e) {}
  }
  function fetchTmdbSeason(meta, season, health) {
    return tmdbGet('tv/' + meta.id + '/season/' + season,
        { language: 'zh-HK' }, health)
      .then(function (data) {
        var eps = parseTmdbSeason(data);
        var needEn = !Object.keys(eps).length ||
          Object.keys(eps).some(function (k) { return !eps[k].summary; });
        if (!needEn) return eps;
        return tmdbGet('tv/' + meta.id + '/season/' + season,
            { language: 'en-US' }, health)
          .then(function (en) {
            return mergeEpisodeMeta(parseTmdbSeason(en), eps);
          });
      });
  }
  function fetchTmdbMeta(entry, health) {
    var kind = tmdbKindForEntry(entry);
    var titles = searchTitles(entry);
    var variants = tmdbSearchVariants(entry);
    var diag = [];
    function tryVariant(i) {
      if (i >= variants.length) return Promise.resolve(null);
      var params = variants[i];
      return tmdbGetDiag('search/' + kind, params, health).then(function (res) {
        var results = (res.data && res.data.results) || [];
        var picked = pickTmdbMatchDiag(results, titles, entry.year, { kind: kind });
        var hit = picked.hit;
        diag.push(params.query + ' ' + params.language +
          (params.first_air_date_year || params.year ? '+年份' : '') +
          ' HTTP ' + res.status + ' 結果 ' + results.length +
          (hit ? ' 配對 ' + (hit.name || hit.title)
               : (picked.best ? ' 最佳候選「' + picked.best.name +
                   '」相似度 ' + picked.best.sim.toFixed(2) : '')));
        if (hit) return hit;
        /* v1.9.3: throttled/offline — stop here instead of firing
           every remaining variant + alternative-title lookup at an
           already-failing server; the miss is not cached either */
        if (isTransientMetaStatus(res.status)) return null;
        /* No direct name match: check alternative titles of the top
           candidates (English alias of a Chinese-named show). */
        if (!results.length) return tryVariant(i + 1);
        var cands = results.slice(0, 3), chain = Promise.resolve(null);
        cands.forEach(function (r) {
          chain = chain.then(function (found) {
            if (found) return found;
            return tmdbGet(kind + '/' + r.id + '/alternative_titles', {},
              health)
              .then(function (d) {
                var alts = ((d && (d.results || d.titles)) || [])
                  .map(function (a) { return a.title; }).filter(Boolean);
                r._altTitles = alts;
                return pickTmdbMatch([r], titles, entry.year,
                  { allowSingle: false, kind: kind });
              }).catch(function () { return null; });
          });
        });
        return chain.then(function (hit2) {
          if (hit2) diag.push('替代片名配對 ' +
            (hit2.name || hit2.title));
          return hit2 || tryVariant(i + 1);
        });
      });
    }
    return tryVariant(0).then(function (hit) {
      setTmdbDiag('搜尋「' + titles.join(' / ') + '」：' + diag.join('；') +
        (hit ? '' : '；冇配對'));
      if (!hit) return null;
      return tmdbGet(kind + '/' + hit.id, { language: 'zh-HK' }, health)
        .then(function (detail) {
          var meta = parseTmdb(detail && detail.id ? detail : hit, kind);
          if (!meta) return null;
          if (meta.summary && meta.poster) return meta;
          return tmdbGet(kind + '/' + hit.id, { language: 'en-US' },
            health)
            .then(function (en) {
              var enMeta = parseTmdb(en, kind);
              if (enMeta) {
                if (!meta.summary) meta.summary = enMeta.summary;
                if (!meta.poster) meta.poster = enMeta.poster;
                if (!meta.backdrop) meta.backdrop = enMeta.backdrop;
                if (!meta.genres.length) meta.genres = enMeta.genres;
                if (!meta.name) meta.name = enMeta.name;
              }
              return meta;
            });
        });
    }).then(function (meta) {
      if (!meta || !hasEpisodeStructure(entry)) return meta;
      var seasons = [];
      (entry.seasonList || []).forEach(function (sn) {
        var ts = tmdbSeasonFor(sn);
        if (seasons.indexOf(ts) < 0) seasons.push(ts);
      });
      seasons = seasons.slice(0, 30);
      var chain = Promise.resolve();
      seasons.forEach(function (sn) {
        chain = chain.then(function () {
          return fetchTmdbSeason(meta, sn, health).then(function (eps) {
            meta.episodes = mergeEpisodeMeta(meta.episodes, eps);
            meta.seasonsLoaded[sn] = true;
          }).catch(function () {});
        });
      });
      return chain.then(function () { return meta; });
    });
  }
  function fetchWikipediaMeta(entry, health) {
    var series = hasEpisodeStructure(entry);
    var zhQ = entry.title + (series ? ' 綜藝 電視節目' : ' 電影');
    var enQ = entry.title + (series ? ' TV series' : ' film');
    return fetchJson(wikipediaUrl(zhQ, 'zh'), null, health).then(function (data) {
      var meta = validateWikipediaMeta(entry,
        parseWikipedia(data, entry.title));
      if (meta && (meta.poster || meta.summary)) return meta;
      return fetchJson(wikipediaUrl(enQ, 'en'), null, health)
        .then(function (d2) {
          return validateWikipediaMeta(entry,
            parseWikipedia(d2, entry.title)) || meta;
        });
    });
  }
  function mergeMeta(primary, fallback) {
    if (!primary) return fallback;
    if (!fallback) return primary;
    if (!primary.poster) primary.poster = fallback.poster;
    if (!primary.backdrop) primary.backdrop = fallback.backdrop;
    if (!primary.summary) primary.summary = fallback.summary;
    if (!primary.genres || !primary.genres.length)
      primary.genres = fallback.genres || [];
    if (!primary.rating) primary.rating = fallback.rating;
    primary.episodes = mergeEpisodeMeta(fallback.episodes, primary.episodes);
    return primary;
  }
  /* Metadata chain: TMDB (key) -> TVMaze/iTunes -> Wikipedia.
     Lazy + cached; never blocks the library UI. */
  function fetchMeta(entry, health) {
    health = health || {};
    var tmdbStep = state.tmdbKey
      ? fetchTmdbMeta(entry, health).catch(function () {
          health.transient = true; return null;
        })
      : Promise.resolve(null);
    return tmdbStep.then(function (meta) {
      if (meta && meta.poster && meta.summary) return meta;
      var fallback;
      if (hasEpisodeStructure(entry)) {
        fallback = timedFetch('https://api.tvmaze.com/singlesearch/shows?q=' +
            encodeURIComponent(entry.title) + '&embed=episodes',
            undefined, FETCH_TIMEOUT_META_MS)
          .then(function (r) {
            if (!r.ok) {
              if (isTransientMetaStatus(r.status))
                health.transient = true;
              return null;
            }
            return r.json();
          })
          .then(function (show) {
            var m = parseTvMaze(show);
            if (!m) return null;
            if (titleSimilarity(entry.title, m.name) < 0.55 &&
                !(entry.year && m.year === entry.year)) return null;
            return timedFetch('https://api.tvmaze.com/shows/' + m.id +
                '/images', undefined, FETCH_TIMEOUT_META_MS)
              .then(function (r) { return r.ok ? r.json() : []; })
              .then(function (imgs) {
                (imgs || []).forEach(function (im) {
                  if (im.type === 'background' && im.resolutions &&
                      im.resolutions.original)
                    m.backdrop = im.resolutions.original.url;
                });
                return m;
              }).catch(function () { return m; });
          }).catch(function () {
            health.transient = true; return null;
          });
      } else {
        fallback = timedFetch('https://itunes.apple.com/search?term=' +
            encodeURIComponent(entry.title) +
            '&media=movie&entity=movie&limit=5',
            undefined, FETCH_TIMEOUT_META_MS)
          .then(function (r) {
            if (!r.ok) {
              if (isTransientMetaStatus(r.status))
                health.transient = true;
              return null;
            }
            return r.json();
          })
          .then(function (data) {
            var m = parseItunes(data, entry.year);
            if (m && titleSimilarity(entry.title, m.name) < 0.55 &&
                !(entry.year && m.year === entry.year)) return null;
            return m;
          }).catch(function () {
            health.transient = true; return null;
          });
      }
      return fallback.then(function (fb) {
        var merged = mergeMeta(meta, fb);
        if (merged && merged.poster && merged.summary) return merged;
        return fetchWikipediaMeta(entry, health).then(function (wiki) {
          var out = mergeMeta(merged,
            validateWikipediaMeta(entry, wiki));
          /* v1.9.3: TMDB never really answered, so this fallback
             meta must not claim tmdbTried and block a later retry */
          if (out && state.tmdbKey && !health.transient)
            out.tmdbTried = true;
          return out;
        });
      });
    });
  }
  /* Detail opened for a TMDB series whose season episodes aren't cached
     yet (e.g. season added later): fetch just that season. */
  function ensureSeasonMeta(entry, season) {
    var meta = metaFor(entry);
    if (!meta || meta.source !== 'tmdb' || meta.kind !== 'tv' ||
        !state.tmdbKey || !hasEpisodeStructure(entry)) return;
    var ts = tmdbSeasonFor(season);
    if (meta.seasonsLoaded && meta.seasonsLoaded[ts]) return;
    fetchTmdbSeason(meta, ts).then(function (eps) {
      meta.episodes = mergeEpisodeMeta(meta.episodes, eps);
      meta.seasonsLoaded = meta.seasonsLoaded || {};
      meta.seasonsLoaded[ts] = true;
      saveMeta(entry, meta);
      if (state.screen === 'detail' && state.detail &&
          state.detail.key === entry.key) renderDetail(true);
    }).catch(function () {});
  }
  var homeRender = createDeferredWriter(
    HOME_RENDER_WINDOW_MS, HOME_RENDER_MAX_MS);
  var homeRenderTimer = null;
  function scheduleHomeRender() {
    clearTimeout(homeRenderTimer);
    homeRenderTimer = setTimeout(function () {
      homeRenderTimer = null;
      /* left home meanwhile: the owed rebuild is dropped, not
         lost — returning home always renderHome()s fresh */
      if (homeRender.flush() && state.screen === 'home') renderHome();
    }, homeRender.mark(Date.now()));
  }
  function cancelHomeRender() {
    clearTimeout(homeRenderTimer); homeRenderTimer = null;
    homeRender.cancel();
  }
  function applyMeta(entry, meta) {
    if (meta.poster) {
      /* v1.6.6: record the URL, load only if already visible in
         the focus window — a poster arriving for a tile far
         offscreen must not fire an image request yet. Tiles
         already showing a poster update in place. */
      /* v1.7.6: indexed poster elements (cacheHomeFocusEls), not a
         full-DOM scan per arrival — 450 tiles x 240 arrivals/min
         was ~108k element checks a minute to find ~2 tiles. The
         query fallback covers any poster outside the home index. */
      var posterEls = (state.screen === 'home' &&
          state.homePosterByKey && state.homePosterByKey[entry.key]) ||
        Array.prototype.filter.call(
          root.querySelectorAll('[data-meta-key]'), function (el) {
            return el.getAttribute('data-meta-key') === entry.key;
          });
      posterEls.forEach(function (el) {
        el.setAttribute('data-poster', meta.poster);
        if (el.classList.contains('has-poster')) {
          el.style.backgroundImage =
            "url('" + meta.poster.replace(/'/g, '%27') + "')";
          var ph = el.querySelector('.ph-title');
          if (ph) ph.style.display = 'none';
        }
      });
      hydrateHomePosters();
    }
    if (state.screen === 'detail' && state.detail &&
        state.detail.key === entry.key) renderDetail(true);
    else if (state.screen === 'home' &&
             ((meta.name && meta.name !== entry.title) ||
              classifyEntry(entry, meta))) scheduleHomeRender();
  }

  /* ----- whole-drive scan (recursive folder traversal; Graph search
         returned nothing on Adams's account while listing worked) ----- */
  /* Read tmdb-key.txt from OneDrive root if present (Adams pastes the
     key there from phone/computer instead of typing it on the TV).
     The key is never logged; the file is left untouched. */
  function setKeyStatus(msg) {
    try { localStorage.setItem(LS.tmdbKeyStatus, msg); } catch (e) {}
  }
  function keyStatus() {
    return localStorage.getItem(LS.tmdbKeyStatus) || '未檢查';
  }
  /* Fetch the key file content: Graph /content with auth first (most
     reliable), downloadUrl as fallback. */
  function fetchKeyFileText(file) {
    return ensureToken(accountForItem(file)).then(function (tok) {
      return timedFetch(GRAPH + '/me/drive/items/' +
        encodeURIComponent(file.id) + '/content',
        { headers: { Authorization: 'Bearer ' + tok } },
        FETCH_TIMEOUT_GRAPH_MS);
    }).then(function (r) {
      if (!r.ok) throw new Error('content HTTP ' + r.status);
      return r.text();
    }).catch(function () {
      var urlP = file['@microsoft.graph.downloadUrl']
        ? Promise.resolve(file['@microsoft.graph.downloadUrl'])
        : freshDownloadUrl(file);
      return urlP.then(function (url) {
        if (!url) throw new Error('no-download-url');
        return timedFetch(url, undefined, FETCH_TIMEOUT_FILE_MS);
      }).then(function (r) {
        if (!r.ok) throw new Error('download HTTP ' + r.status);
        return r.text();
      });
    });
  }
  /* Test TMDB with the saved key; result text (no key) shown in
     settings so Adams can photograph it. */
  function testTmdb() {
    if (!state.tmdbKey) {
      var noKey = '未設定 Key，冇得測試';
      try { localStorage.setItem(LS.tmdbTest, noKey); } catch (e) {}
      return Promise.resolve(noKey);
    }
    var key = state.tmdbKey, qs = 'query=' +
      encodeURIComponent('War of the Genders') + '&language=zh-HK';
    var headers = null;
    if (key.split('.').length === 3 && key.length > 60)
      headers = { Authorization: 'Bearer ' + key };
    else qs += '&api_key=' + encodeURIComponent(key);
    return timedFetch('https://api.themoviedb.org/3/search/tv?' + qs,
        headers ? { headers: headers } : undefined,
        FETCH_TIMEOUT_META_MS)
      .then(function (r) {
        return r.json().catch(function () { return {}; })
          .then(function (j) {
            var msg;
            if (r.ok && j.results && j.results.length)
              msg = '成功（HTTP ' + r.status + '，搵到 ' +
                j.results.length + ' 個結果）';
            else if (r.status === 401)
              msg = '失敗（HTTP 401，Key 唔啱或者未啟用）';
            else msg = '失敗（HTTP ' + r.status + '）';
            try { localStorage.setItem(LS.tmdbTest,
              msg + ' ' + fmtDate(new Date().toISOString())); } catch (e) {}
            return msg;
          });
      }).catch(function () {
        var msg = '失敗（連唔到 TMDB，可能係網絡/CORS）';
        try { localStorage.setItem(LS.tmdbTest, msg); } catch (e) {}
        return msg;
      });
  }
  function importTmdbKeyFile(file) {
    if (!file) {
      setKeyStatus('搵唔到 tmdb-key.txt 檔案');
      if (!state.tmdbKey)
        toast('未搵到 tmdb-key.txt：將 TMDB Key 貼入 OneDrive 嘅 ' +
          'tmdb-key.txt，先有封面同每集簡介', 7000);
      return Promise.resolve(false);
    }
    var stamp = [file.id, file.eTag || '', file.lastModifiedDateTime || '',
      file.size || ''].join('|');
    var lastStamp = localStorage.getItem(LS.tmdbKeyFile) || '';
    if (!shouldImportKeyFile(state.tmdbKey, stamp, lastStamp)) {
      if (stamp !== lastStamp) localStorage.setItem(LS.tmdbKeyFile, stamp);
      setKeyStatus(state.tmdbKey
        ? '搵到檔案，Key 已設定（冇變化）' : '搵到檔案，但未匯入');
      return Promise.resolve(false);
    }
    return fetchKeyFileText(file).then(function (text) {
      var key = extractTmdbKey(text);
      if (!key) {
        setKeyStatus('搵到檔案，但內容唔係有效嘅 TMDB Key');
        toast('tmdb-key.txt 入面搵唔到有效嘅 TMDB Key，' +
          '請確認檔案內容係完整嘅 Key', 6000);
        return false;
      }
      localStorage.setItem(LS.tmdbKeyFile, stamp);
      var changed = key !== state.tmdbKey;
      state.tmdbKey = key;
      localStorage.setItem(LS.tmdbKey, key);
      clearMetaCache();
      setKeyStatus('已由 tmdb-key.txt 匯入 Key');
      if (changed)
        toast('已由 OneDrive 讀取 TMDB Key，重新搵封面同簡介中…', 5000);
      return testTmdb().then(function () { return changed; });
    }).catch(function (e) {
      setKeyStatus('搵到檔案，但讀取失敗（' +
        String(e && e.message || e) + '）');
      toast('讀唔到 tmdb-key.txt，請稍後撳重新掃描再試', 5000);
      return false;
    });
  }

  /* Per-account library cache + delta: one account expiring or failing
     never wipes or blocks the others. */
  function saveLibraryCache(acct) {
    if (!acct) return false;
    var data = { v: LIBRARY_CACHE_VERSION, at: Date.now(), deltaLink: acct.deltaLink || '',
      videos: acct.videos.map(compactItem),
      subtitles: acct.subtitles.map(compactItem),
      keyFile: acct.keyFile ? compactItem(acct.keyFile) : null };
    try {
      localStorage.setItem(LS.libraryPrefix + acct.id, JSON.stringify(data));
      state.libraryCacheError = false;
      acct._cacheOk = true;
      /* the cache now carries the current deltaLink; the separate
         tiny key (v1.8.2) would only be older, drop it */
      try { localStorage.removeItem(libraryDeltaKey(acct.id)); }
      catch (e) {}
      return true;
    } catch (e) {
      state.libraryCacheError = true;   /* quota: keep in-memory only */
      acct._cacheOk = false;
      return false;
    }
  }
  /* Persist ONLY the deltaLink (v1.8.2): a no-change delta used to
     rewrite the whole library cache (~0.9MB JSON for 1600 files in
     simulation) just to store the fresh link, and fetchDeltaToken
     did the same after every full scan. Guard: never persist a
     link newer than the library on disk — if the last cache save
     failed (quota), the on-disk library is older than this link
     and the next launch would skip real changes, so keep the old
     link and let delta replay them instead. */
  function persistDeltaLink(acct) {
    if (!acct || !acct.deltaLink || acct._cacheOk === false)
      return false;
    try {
      localStorage.setItem(libraryDeltaKey(acct.id), acct.deltaLink);
      return true;
    } catch (e) { return false; }
  }
  function loadLibraryCache(acct) {
    try {
      var d = sanitizeLibraryCache(JSON.parse(localStorage.getItem(
        LS.libraryPrefix + acct.id) || 'null'));
      if (!d) return null;
      /* a separately persisted link is never older than the one
         inside the cache (saveLibraryCache clears it on success) */
      var dl = localStorage.getItem(libraryDeltaKey(acct.id));
      if (dl) d.deltaLink = dl;
      return d;
    } catch (e) { return null; }
  }
  /* Rebuild the merged library from every account's items. */
  function applyLibrary() {
    var merged = mergeAccountLibraries(state.accounts);
    state.allVideos = merged.videos; state.subtitles = merged.subtitles;
    state.keyFile = merged.keyFile;
    state.itemById = {};
    merged.videos.forEach(function (v) {
      state.itemById[itemUid(v)] = v;
      if (!state.itemById[v.id]) state.itemById[v.id] = v; /* legacy resume */
    });
    state.library = groupLibrary(merged.videos);
    state.scanned = state.accounts.some(function (a) { return a.scanned; });
  }
  function afterLibraryUpdate() {
    importTmdbKeyFile(state.keyFile).then(function () {
      if (state.library) state.library.all.forEach(queueMeta);
      if (state.screen === 'home') renderHome();
    });
  }
  function setSyncStatus(text) {
    state.syncStatus = text;
    var el = document.querySelector('.head .path');
    if (el && state.library) el.textContent = libraryPathText();
  }
  function libraryPathText() {
    if (!state.library) return state.syncStatus || '';
    var bad = state.accounts.filter(function (a) { return a.error; });
    return state.library.series.length + ' 套劇集・' +
      state.library.movies.length + ' 套電影' +
      (state.accounts.length > 1
        ? '・' + state.accounts.length + ' 個帳戶' : '') +
      (bad.length ? '・' + bad.map(function (a) {
          return a.name + ' ' + a.error; }).join('、') : '') +
      (state.syncStatus ? '　' + state.syncStatus : '');
  }
  /* Background incremental update via Graph delta, per account. */
  function deltaUpdate(acct) {
    if (!acct.deltaLink) return fullScan(acct, false);
    setSyncStatus('更新中…');
    var items = [], link = acct.deltaLink;
    var wasError = acct.error;
    /* v1.8.6: delta pages go through graphGet like every other
       Graph read — before, this raw fetch threw a 429/503
       straight into a full traversal against the throttled
       server and never refreshed on a 401; the shared collector
       also bounds pagination cycles. A 410 (delta token expired)
       still lands in the catch below and falls back to full
       scan, exactly as the old explicit check did. */
    return collectGraphPages(function (u) { return graphGet(u, acct); },
      link, {}).then(function (r) {
      items = r.items;
      link = r.deltaLink || link;
      var merged = mergeDelta({ videos: acct.videos,
        subtitles: acct.subtitles, keyFile: acct.keyFile }, items);
      acct.deltaLink = link; acct.error = ''; acct.scanned = true;
      /* No-change delta (v1.8.2, efficiency): the common startup
         case. Before, even an empty delta regrouped the whole
         library (groupLibrary ~127ms for 1600 files on desktop
         CPU, far more on a TV), rewrote the ~0.9MB cache, rebuilt
         the home page twice and re-queued metadata for every
         title — all to show exactly what the cache already
         rendered. Now: keep the existing entry objects, persist
         only the fresh deltaLink, update the header status text
         in place. Metadata queueing already happened at startup
         (forceKeyFileCheck), and the key file is unchanged, so
         nothing is skipped that anything depends on. A previous
         error still takes the full path so the header clears. */
      if (!merged.changed && !wasError) {
        persistDeltaLink(acct);
        setSyncStatus('已更新');
        return;
      }
      acct.videos = tagAccountItems(merged.videos, acct);
      acct.subtitles = tagAccountItems(merged.subtitles, acct);
      acct.keyFile = merged.keyFile
        ? tagAccountItems([merged.keyFile], acct)[0] : null;
      applyLibrary();
      saveLibraryCache(acct);
      setSyncStatus('已更新');
      if (state.screen === 'home') renderHome();
      afterLibraryUpdate();
    }).catch(function (e) {
      if (String(e && e.message) === 'refresh-failed' ||
          String(e && e.message) === 'no-refresh') {
        acct.error = '登入已失效';   /* keep its cache, others unaffected */
        setSyncStatus('');
        if (state.screen === 'home') renderHome();
        return null;
      }
      /* delta token expired/failed: full traversal in background,
         cached library stays usable meanwhile */
      return fullScan(acct, false);
    });
  }
  function fetchDeltaToken(acct) {
    /* v1.8.6: graphGet too (401 refresh + 429/503 retry); a
       failure still just leaves the older deltaLink in place */
    return graphGet(GRAPH + '/me/drive/root/delta?token=latest', acct)
      .then(function (j) {
        if (j && j['@odata.deltaLink']) {
          acct.deltaLink = j['@odata.deltaLink'];
          /* v1.8.2: store just the link, not another full cache
             rewrite seconds after fullScan already saved it */
          persistDeltaLink(acct);
        }
      }).catch(function () {});
  }
  function fullScan(acct, blocking) {
    if (blocking) {
      state.screen = 'home'; state.view = 'home';
      root.innerHTML = '<div class="screen">' + homeHeaderHtml() +
        '<div id="status">掃描 ' + esc(acct.name || 'OneDrive') +
        ' 片庫中…</div></div>';
      wireHeader();
    } else setSyncStatus('更新中…');
    return traverseDrive(function (folderId) {
      return fetchAll(childrenUrl(folderId), 5000, acct);
    }, { maxDepth: 8, maxFolders: 500, maxVideos: 2000,
      concurrency: SCAN_CONCURRENCY },
    function (p) {
      var el = document.getElementById('status');
      if (el && blocking) el.textContent = '掃描 ' +
        (acct.name || 'OneDrive') + ' 片庫中… 已掃 ' +
        p.folders + ' 個資料夾 / 搵到 ' + p.videos + ' 條片';
      else if (!blocking)
        setSyncStatus('更新中… 已掃 ' + p.folders + ' 個資料夾');
    }).then(function (res) {
      acct.videos = tagAccountItems(res.videos, acct);
      acct.subtitles = tagAccountItems(res.subtitles, acct);
      acct.keyFile = res.keyFile
        ? tagAccountItems([res.keyFile], acct)[0] : null;
      acct.scanned = true; acct.error = '';
      applyLibrary();
      saveLibraryCache(acct);
      setSyncStatus('已更新');
      if (state.screen === 'home' || blocking) renderHome();
      afterLibraryUpdate();
      fetchDeltaToken(acct);
    }).catch(function (e) {
      if (String(e && e.message) === 'refresh-failed' ||
          String(e && e.message) === 'no-refresh')
        acct.error = '登入已失效';
      else acct.error = '更新失敗';
      setSyncStatus('');
      if (state.accounts.length === 1 && !acct.scanned)
        libraryError(e, acct);
      else if (state.screen === 'home') renderHome();
    });
  }
  /* Cheap root listing on every start until a TMDB key is saved, so a
     tmdb-key.txt added after the library cache was built is picked up
     even if delta update misses it. Tries each account in turn. */
  function forceKeyFileCheck() {
    if (state.tmdbKey) return Promise.resolve(false);
    var chain = Promise.resolve(false);
    state.accounts.forEach(function (acct) {
      chain = chain.then(function (done) {
        if (done || state.tmdbKey) return true;
        return fetchAll(childrenUrl(null), 500, acct).then(function (items) {
          var file = null;
          (items || []).forEach(function (it) {
            if (it && it.file && isTmdbKeyFileName(it.name)) file = it;
          });
          if (file) {
            acct.keyFile = tagAccountItems([file], acct)[0];
            applyLibrary();
          }
          return importTmdbKeyFile(acct.keyFile || state.keyFile);
        }).catch(function () { return false; });
      });
    });
    return chain;
  }
  /* Start: every account's cached library instantly (merged), then each
     account delta-updates in turn in the background. Blocking scan only
     when no account has a cache. 重新掃描 forces full traversal of all. */
  function scanAndShowHome(force) {
    if (!state.accounts.length) { startDeviceLogin(); return; }
    var anyCache = false;
    state.accounts.forEach(function (acct) {
      var cache = loadLibraryCache(acct);
      if (cache && cache.videos.length) {
        anyCache = true;
        acct.deltaLink = cache.deltaLink || '';
        acct.videos = tagAccountItems(cache.videos, acct);
        acct.subtitles = tagAccountItems(cache.subtitles || [], acct);
        acct.keyFile = cache.keyFile
          ? tagAccountItems([cache.keyFile], acct)[0] : null;
        acct.scanned = true;
        acct._needsRescan = cacheNeedsRescan(cache);
      }
    });
    applyLibrary();
    if (anyCache) {
      renderHome();
      forceKeyFileCheck().then(function () {
        if (state.library) state.library.all.forEach(queueMeta);
        if (state.screen === 'home') renderHome();
      });
    }
    var chain = Promise.resolve();
    state.accounts.forEach(function (acct, i) {
      chain = chain.then(function () {
        if (force || !acct.scanned || acct._needsRescan)
          return fullScan(acct, !anyCache && i === 0);
        return deltaUpdate(acct);
      });
    });
    chain.then(function () {
      /* Refresh failure never pops a login screen over the library:
         cached home stays usable, accounts are marked 登入已失效 in
         the header/settings, re-login is Adams's choice there. */
      if (state.accounts.length &&
          state.accounts.every(function (a) { return a.error; })) {
        if (!state.library) applyLibrary();
        if (state.screen !== 'player' && state.screen !== 'settings')
          renderHome();
        toast('登入已失效：片庫快取照常睇，去「設定」重新加入帳戶修復',
          7000);
      }
    });
  }

  /* ----- Netflix-style home ----- */
  function homeHeaderHtml() {
    return '<div class="head"><h1>OneDrive 片庫</h1>' +
      '<div class="path">' + esc(libraryPathText()) +
      '</div><div class="spacer"></div>' +
      '<span class="hbtn" data-h="categories">分類</span>' +
      '<span class="hbtn" data-h="search">搜尋</span>' +
      '<span class="hbtn" data-h="rescan">重新掃描</span>' +
      '<span class="hbtn" data-h="folders">檔案夾</span>' +
      '<span class="hbtn" data-h="settings">設定</span></div>';
  }
  function posterHtml(entry, extraClass) {
    var meta = metaFor(entry);
    var poster = posterFor(entry, meta);
    var hue = titleHue(entry.title);
    /* v1.6.6: poster URL rides in data-poster; hydrateHomePosters
       loads only the window around the focus (see
       posterHydrateRanges). Gradient + clean title placeholder
       until then. */
    return '<div class="poster ' + (extraClass || '') +
      '" data-meta-key="' + esc(entry.key) + '"' +
      (poster ? ' data-poster="' + esc(poster) + '"' : '') +
      ' style="background:linear-gradient(150deg,hsl(' + hue +
      ',55%,32%),hsl(' + ((hue + 60) % 360) + ',60%,16%))">' +
      '<div class="ph-title">' + esc(cleanDisplayTitle(entry.title)) +
      '</div></div>';
  }
  /* The same entry is tiled in several rows (category + 劇集/電影
     + 最近更新/片單); scanning its episodes per tile would multiply
     the work, so watch info is memoised per render (renderHome
     resets the cache, so returning from playback re-reads resume). */
  function cachedEntryWatchInfo(entry) {
    var cache = state.watchInfoCache;
    if (cache && entry && typeof entry === 'object') {
      if (cache.has(entry)) return cache.get(entry);
      var info = entryWatchInfo(entry, resumeStore());
      cache.set(entry, info);
      return info;
    }
    return entryWatchInfo(entry, resumeStore());
  }
  function entryMetaLine(entry) {
    var bits = [];
    if (entry.year) bits.push(entry.year);
    if (entry.edition) bits.push(entry.edition);
    if (entry.type === 'series') {
      bits.push(seasonCountLabel(entry));
    }
    /* before rating/watchlist so the nowrap meta line never cuts
       the watch state off the card (v1.10.10) */
    var watchLabel = cachedEntryWatchInfo(entry).label;
    if (watchLabel) bits.push(watchLabel);
    var meta = metaFor(entry);
    if (meta && meta.rating) bits.push('★ ' + meta.rating);
    if (isInWatchlist(watchlistJson.get(), entry.key))
      bits.push('✓ 我的片單');
    if (state.accounts.length > 1 && entry.accounts &&
        entry.accounts.length)
      bits.push(entry.accounts.join(' + '));
    return bits.join('　');
  }
  function buildHomeRows() {
    if (state.homeSearch) {
      var found = searchLibrary(state.library.all, state.homeSearch,
        metaFor);
      return [{ title: '搜尋「' + state.homeSearch + '」・' +
        (found.length ? found.length + ' 套' : '搵唔到，返回鍵回主頁'),
        kind: 'entry', items: found }];
    }
    var rows = [], store = resumeStore();
    var entryIdx = entryIndexByItemUid(state.library.all);
    var cont = Object.keys(store).map(function (id) {
      var item = state.itemById[id];
      var rec = store[id];
      if (!item || !rec || !resumeDecision(rec, rec.d)) return null;
      var p = parseFilename(item.name,
        item.parentReference && item.parentReference.path);
      return { item: item, entry: entryIdx[itemUid(item)] || null,
               parsed: p, resume: rec };
    }).filter(Boolean).sort(function (a, b) {
      return (b.resume.at || 0) - (a.resume.at || 0);
    }).slice(0, 20);
    if (cont.length) rows.push({ title: '繼續睇', kind: 'continue', items: cont });
    var mine = watchlistEntries(state.library.all, watchlistStore());
    if (mine.length)
      rows.push({ title: '我的片單', kind: 'entry', items: mine });
    /* 最近更新 (v1.8.4): newest files first, right under
       繼續睇/我的片單 and above the alphabetical category rows,
       so a just-added title/episode is reachable without search.
       kind 'entry' reuses tile focus, blue-key watchlist and
       detail opening unchanged. */
    var recent = recentEntries(state.library.all);
    if (recent.length)
      rows.push({ title: '最近更新', kind: 'entry', items: recent });
    var byCat = {};
    state.library.all.forEach(function (e) {
      var c = classifyEntry(e, metaFor(e));
      if (c) (byCat[c] = byCat[c] || []).push(e);
    });
    categoryRows(byCat).forEach(function (r) { rows.push(r); });
    if (state.library.series.length)
      rows.push({ title: '劇集', kind: 'entry', items: state.library.series });
    if (state.library.movies.length)
      rows.push({ title: '電影', kind: 'entry', items: state.library.movies });
    if (state.library.others.length)
      rows.push({ title: '其他影片', kind: 'entry', items: state.library.others });
    return rows;
  }
  function buildHomeHero() {
    var cont = null, entry = null;
    state.homeRows.forEach(function (row) {
      if (row.kind === 'continue' && row.items.length && !cont)
        cont = row.items[0];
      if (row.kind === 'entry' && row.items.length && !entry)
        entry = row.items[0];
    });
    if (cont) return { kind: 'continue', cont: cont, entry: cont.entry };
    if (entry) return { kind: 'entry', entry: entry };
    return null;
  }
  function heroHtml() {
    var hero = state.homeHero;
    if (!hero) return '';
    var entry = hero.entry, meta = entry ? (metaFor(entry) || {}) : {};
    var bg = meta.backdrop || (entry ? posterFor(entry, meta) : '') || '';
    var title, kicker, metaLine, summary, btn;
    if (hero.kind === 'continue') {
      var it = hero.cont;
      var pct = it.resume.d
        ? Math.min(100, Math.round(it.resume.t / it.resume.d * 100)) : 0;
      var epLabel = it.parsed.episode != null
        ? (isYearSeason(it.parsed.season)
             ? it.parsed.season + '年 第' + it.parsed.episode + '集' +
               (it.parsed.airDate ? ' · ' + it.parsed.airDate : '')
             : (it.parsed.episodeLabel && !it.parsed.airDate
                 ? it.parsed.episodeLabel
                 : 'S' + it.parsed.season + ' 第' + it.parsed.episode + '集')) : '';
      title = entry ? displayTitles(entry, meta).title
                    : cleanDisplayTitle(it.parsed.title);
      kicker = '繼續睇';
      metaLine = [epLabel, '睇咗 ' + pct + '%'].filter(Boolean).join('　·　');
      summary = meta.summary || '';
      btn = '▶ 繼續播放';
    } else {
      title = displayTitles(entry, meta).title;
      kicker = entry.type === 'series' ? '劇集' : '電影';
      metaLine = entryMetaLine(entry);
      summary = meta.summary || '';
      btn = entry.type === 'series' ? '▶ 揀集播放' : '▶ 播放';
    }
    return '<div class="hero">' +
      (bg ? '<div class="hero-bg" style="background-image:url(\'' +
        esc(bg).replace(/'/g, '%27') + '\')"></div>' : '') +
      '<div class="hero-shade"></div><div class="hero-info">' +
      '<div class="hero-kicker">' + esc(kicker) + '</div>' +
      '<div class="hero-title">' + esc(title) + '</div>' +
      (metaLine ? '<div class="hero-meta">' + esc(metaLine) + '</div>' : '') +
      (summary ? '<div class="hero-summary">' + esc(summary) + '</div>' : '') +
      '<div><span class="hero-btn" id="hero-btn">' + esc(btn) +
      '</span></div></div></div>';
  }
  function activateHero() {
    var hero = state.homeHero;
    if (!hero) return;
    if (hero.kind === 'continue') {
      state.siblings = state.subtitles;
      playVideo(hero.cont.item, 'home',
        hero.entry ? playerCtxFallback(hero.cont.item) : null);
    } else openDetail(hero.entry);
  }
  function renderHome() {
    /* rows are about to be rebuilt: an open category menu would
       point at stale row indexes, so it closes (v1.9.5) */
    if (state.catMenuOpen) closeCategoryMenu(true);
    /* a fresh render already includes every arrived meta, so any
       owed deferred rebuild is redundant */
    cancelHomeRender();
    state.screen = 'home'; state.view = 'home';
    state.watchInfoCache =
      (typeof WeakMap !== 'undefined') ? new WeakMap() : null;
    state.homeRows = buildHomeRows();
    if (state.homeFocusMem && state.homeArea === 'rows' &&
        state.headerFocus < 0 && !state.homeSearch) {
      var restored = homeFocusRestore(state.homeRows,
        state.homeFocusMem, state.homeRow, state.homeCol);
      state.homeRow = restored.row; state.homeCol = restored.col;
    }
    if (state.homeRow >= state.homeRows.length) state.homeRow = 0;
    var curRow = state.homeRows[state.homeRow];
    if (!curRow || !curRow.items.length) state.homeCol = 0;
    else if (state.homeCol >= curRow.items.length)
      state.homeCol = curRow.items.length - 1;
    if (state.homeCol < 0) state.homeCol = 0;
    /* search with no hits: focus the header (搜尋, index 1 since
       分類 joined the header in v1.9.5) instead of an empty row
       with no visible focus (v1.6.7) */
    if (state.homeSearch && state.headerFocus < 0 &&
        !state.homeRows.some(function (r) { return r.items.length; }))
      state.headerFocus = 1;
    if (!state.homeRows.length) {
      root.innerHTML = '<div class="screen">' + homeHeaderHtml() +
        '<div id="status">OneDrive 入面未搵到影片。將片放入 OneDrive，' +
        '再撳「重新掃描」；或者去「檔案夾」睇下。</div></div>';
      wireHeader();
      cacheHomeFocusEls();
      state.headerFocus = 2;   /* 重新掃描 (分類/搜尋 come first) */
      state.keyHandler = homeKeys;
      paintHomeFocus();
      return;
    }
    var rowsHtml = state.homeRows.map(function (row, ri) {
      var tiles = row.items.map(function (it, ci) {
        if (row.kind === 'continue') {
          var pct = it.resume.d
            ? Math.min(100, Math.round(it.resume.t / it.resume.d * 100)) : 0;
          var epLabel = it.parsed.episode != null
            ? (isYearSeason(it.parsed.season)
                 ? it.parsed.season + '年 第' + it.parsed.episode + '集' +
                   (it.parsed.airDate ? ' · ' + it.parsed.airDate : '')
                 : (it.parsed.episodeLabel && !it.parsed.airDate
                     ? it.parsed.episodeLabel
                     : 'S' + it.parsed.season + ' 第' + it.parsed.episode + '集')) : '';
          return '<div class="ptile" data-r="' + ri + '" data-c="' + ci + '">' +
            (it.entry ? posterHtml(it.entry)
                      : '<div class="poster"><div class="ph-title">' +
                        esc(cleanDisplayTitle(it.parsed.title)) + '</div></div>') +
            '<div class="pname">' + esc(cleanDisplayTitle(it.parsed.title)) + '</div>' +
            '<div class="pmeta">' + esc(epLabel) + '　睇咗 ' + pct + '%' +
            (state.accounts.length > 1 && it.item._accountName
              ? '　' + esc(it.item._accountName) : '') + '</div>' +
            '<div class="progress"><i style="width:' + pct + '%"></i></div></div>';
        }
        var itMeta = metaFor(it);
        var watchPct = cachedEntryWatchInfo(it).pct;
        return '<div class="ptile" data-r="' + ri + '" data-c="' + ci + '">' +
          posterHtml(it) +
           '<div class="pname">' + esc(displayTitles(it, itMeta).title) + '</div>' +
          '<div class="pmeta">' + esc(entryMetaLine(it)) + '</div>' +
          (watchPct ? '<div class="progress"><i style="width:' +
            watchPct + '%"></i></div>' : '') + '</div>';
      }).join('');
      return '<div class="hrow"><div class="hrow-title">' + esc(row.title) +
        '<span class="hrow-pos" data-pos="' + ri + '"></span></div>' +
        '<div class="htrack" data-row="' + ri + '">' + tiles + '</div></div>';
    }).join('');
    state.homeHero = buildHomeHero();
    if (!state.homeHero) state.homeArea = 'rows';
    root.innerHTML = '<div class="screen home-screen">' + homeHeaderHtml() +
      '<div id="homewrap"><div id="homerows">' + heroHtml() + rowsHtml +
      '</div></div></div>';
    wireHeader();
    cacheHomeFocusEls();
    var heroBtn = document.getElementById('hero-btn');
    if (heroBtn) {
      heroBtn.onclick = function () {
        state.homeArea = 'hero'; state.headerFocus = -1;
        paintHomeFocus(); activateHero();
      };
      heroBtn.onmouseenter = function () {
        state.homeArea = 'hero'; state.headerFocus = -1; paintHomeFocus();
      };
    }
    root.querySelectorAll('.ptile').forEach(function (el) {
      el.onclick = function () {
        state.homeRow = +el.getAttribute('data-r');
        state.homeCol = +el.getAttribute('data-c');
        state.homeArea = 'rows';
        state.headerFocus = -1; paintHomeFocus(); activateHome();
      };
      el.onmouseenter = function () {
        state.homeRow = +el.getAttribute('data-r');
        state.homeCol = +el.getAttribute('data-c');
        state.homeArea = 'rows';
        state.headerFocus = -1; paintHomeFocus();
      };
    });
    state.keyHandler = homeKeys;
    paintHomeFocus();
  }
  /* Focus paint touches only the previously and newly focused
     elements (cached at render), not every tile on every keypress. */
  function cacheHomeFocusEls() {
    var els = {};
    root.querySelectorAll('.hbtn').forEach(function (el, i) {
      els['header:' + i] = el;
    });
    var heroBtn = document.getElementById('hero-btn');
    if (heroBtn) els.hero = heroBtn;
    var posters = {}, postersByKey = {};
    root.querySelectorAll('.ptile').forEach(function (el) {
      els['tile:' + el.getAttribute('data-r') + ':' +
          el.getAttribute('data-c')] = el;
      var p = el.querySelector('.poster');
      if (p) {
        posters[el.getAttribute('data-r') + ':' +
                el.getAttribute('data-c')] = p;
        var mk = p.getAttribute('data-meta-key');
        if (mk) (postersByKey[mk] = postersByKey[mk] || []).push(p);
      }
    });
    state.homePosterEls = posters;
    state.homePosterByKey = postersByKey;
    state.homeFocusEls = els;
    state.homeFocusPrev = '';
    state.homeTracks = [];
    root.querySelectorAll('.htrack').forEach(function (track) {
      state.homeTracks.push(track);
    });
    state.homePosEls = [];
    root.querySelectorAll('.hrow-pos').forEach(function (el) {
      state.homePosEls.push(el);
    });
    state.homeRowsEl = document.getElementById('homerows');
  }
  function paintHomeFocus() {
    if (state.homeArea === 'rows' && state.headerFocus < 0 &&
        !state.homeSearch) {
      var memRow = state.homeRows[state.homeRow];
      var memItem = memRow && memRow.items[state.homeCol];
      if (memRow && memItem) {
        state.homeFocusMem = {
          rowTitle: memRow.title, rowKind: memRow.kind,
          key: memRow.kind === 'continue'
            ? (memItem.entry && memItem.entry.key) || ''
            : memItem.key || '',
          uid: memRow.kind === 'continue' ? itemUid(memItem.item)
            : (memItem.item ? itemUid(memItem.item) : '')
        };
      }
    }
    if (!state.homeFocusEls) cacheHomeFocusEls();
    var next = homeFocusKey(state.headerFocus, state.homeArea,
                            state.homeRow, state.homeCol);
    var change = focusChange(state.homeFocusPrev, next);
    if (change.off && state.homeFocusEls[change.off])
      state.homeFocusEls[change.off].classList.remove('focus');
    if (change.on && state.homeFocusEls[change.on])
      state.homeFocusEls[change.on].classList.add('focus');
    state.homeFocusPrev = next;
    var rowsEl = state.homeRowsEl;
    if (rowsEl) {
      var heroH = state.homeHero ? 422 : 0;
      var off = (state.homeArea === 'hero' || state.homeRow === 0)
        ? 0 : heroH + (state.homeRow - 1) * 480;
      rowsEl.style.transform = 'translateY(' + (-off) + 'px)';
    }
    (state.homeTracks || []).forEach(function (track) {
      var ri = +track.getAttribute('data-row');
      var col = (ri === state.homeRow && state.homeArea === 'rows')
        ? state.homeCol : 0;
      track.style.transform =
        'translateX(' + (-Math.max(0, col - 5) * 252) + 'px)';
    });
    /* focused row title shows col / count (+ jump hint) (v1.6.7) */
    (state.homePosEls || []).forEach(function (el) {
      var ri = +el.getAttribute('data-pos');
      var row = state.homeRows[ri];
      var txt = (ri === state.homeRow && state.homeArea === 'rows' &&
          state.headerFocus < 0 && row)
        ? homeRowPosition(state.homeCol, row.items.length,
            state.homeRows.length) : '';
      if (el.textContent !== txt) el.textContent = txt;
    });
    hydrateHomePosters();
  }
  /* Load poster backgrounds only inside the focus window
     (posterHydrateRanges); each tile loads at most once per render
     (has-poster marks it done). Cached elements only — no DOM scan
     per keypress. */
  function hydrateHomePosters() {
    if (state.screen !== 'home' || !state.homePosterEls) return;
    var lens = (state.homeRows || []).map(function (r) {
      return r.items.length;
    });
    posterHydrateRanges(state.homeRow, state.homeCol, lens)
      .forEach(function (range) {
        for (var c = range.from; c <= range.to; c++) {
          var el = state.homePosterEls[range.row + ':' + c];
          if (!el || el.classList.contains('has-poster')) continue;
          var url = el.getAttribute('data-poster');
          if (!url) continue;
          el.style.backgroundImage =
            "url('" + url.replace(/'/g, '%27') + "')";
          el.classList.add('has-poster');
          var ph = el.querySelector('.ph-title');
          if (ph) ph.style.display = 'none';
        }
      });
  }
  function homeKeys(key) {
    if (key === 'back' && state.homeSearch) {
      state.homeSearch = ''; state.homeRow = 0; state.homeCol = 0;
      state.homeArea = 'hero'; state.headerFocus = -1;
      renderHome(); return;
    }
    if (key === 'blue' && state.headerFocus < 0 &&
        state.homeArea === 'rows') {
      var brow = state.homeRows[state.homeRow];
      var bit = brow && brow.items[state.homeCol];
      var bentry = bit && (brow.kind === 'continue' ? bit.entry : bit);
      if (bentry) {
        toggleWatchlistEntry(bentry);
        renderHome();
        var nrow = state.homeRows[state.homeRow];
        if (nrow) state.homeCol = Math.min(state.homeCol,
          nrow.items.length - 1);
        paintHomeFocus();
      }
      return;
    }
    if (key === 'speedup' || key === 'speeddown') {
      /* CH+/CH- page through home rows (v1.10.30); from the
         hero/header they enter the rows, never land on an
         empty row, and the column clamps like a D-pad step */
      var counts = state.homeRows.map(function (r) {
        return r.items.length;
      });
      var cur = (state.headerFocus >= 0 ||
        state.homeArea === 'hero') ? -1 : state.homeRow;
      var target = homeChannelJump(counts, cur, key);
      if (target >= 0 && counts[target] > 0) {
        state.homeRow = target;
        state.homeArea = 'rows';
        state.headerFocus = -1;
        state.homeCol = Math.max(0, Math.min(state.homeCol,
          counts[target] - 1));
        paintHomeFocus();
      }
      return;
    }
    var headerCount = root.querySelectorAll('.hbtn').length;
    if (state.headerFocus >= 0) {
      if (key === 'left') state.headerFocus = Math.max(0, state.headerFocus - 1);
      else if (key === 'right')
        state.headerFocus = Math.min(headerCount - 1, state.headerFocus + 1);
      else if (key === 'down' && state.homeRows.some(
          function (r) { return r.items.length; })) {
        state.headerFocus = -1;
        state.homeArea = state.homeHero ? 'hero' : 'rows';
      }
      else if (key === 'ok') {
        var btns = root.querySelectorAll('.hbtn');
        headerAction(btns[state.headerFocus].getAttribute('data-h'));
        return;
      }
      paintHomeFocus(); return;
    }
    if (state.homeArea === 'hero') {
      if (key === 'up') state.headerFocus = 0;
      else if (key === 'down') state.homeArea = 'rows';
      else if (key === 'ok') { activateHero(); return; }
      else return;
      paintHomeFocus(); return;
    }
    var row = state.homeRows[state.homeRow];
    if (!row) return;
    if (!row.items.length) {
      /* empty row (search, no hits): up to the header, other keys
         no-op — never col -1 / invisible focus (v1.6.7) */
      if (key === 'up') { state.headerFocus = 0; paintHomeFocus(); }
      return;
    }
    if (key === 'up') {
      if (state.homeRow === 0) {
        if (state.homeHero) state.homeArea = 'hero';
        else state.headerFocus = 0;
      }
      else {
        state.homeRow--;
        state.homeCol = Math.min(state.homeCol,
          state.homeRows[state.homeRow].items.length - 1);
      }
    } else if (key === 'down') {
      if (state.homeRow < state.homeRows.length - 1) {
        state.homeRow++;
        state.homeCol = Math.min(state.homeCol,
          state.homeRows[state.homeRow].items.length - 1);
      }
    } else if (key === 'left' || key === 'right' ||
               key === 'ff' || key === 'rw')
      state.homeCol = homeRowMove(state.homeCol, row.items.length, key);
    else if (key === 'ok') { activateHome(); return; }
    else return;
    paintHomeFocus();
  }
  function activateHome() {
    var row = state.homeRows[state.homeRow];
    if (!row) return;
    var it = row.items[state.homeCol];
    if (!it) return;
    if (row.kind === 'continue') {
      state.siblings = state.subtitles;
      playVideo(it.item, 'home', playerCtxFallback(it.item));
    } else openDetail(it);
  }

  /* Category jump menu overlay (v1.9.5): lists every current
     home row (title + count, the row you are on marked 目前);
     OK jumps to that row, back closes and returns focus to the
     header 分類 button. The overlay lives on document.body so a
     home re-render cannot half-wipe it — renderHome closes it
     first instead. Colour keys do nothing here (blue must not
     toggle the watchlist behind the menu). */
  function openCategoryMenu() {
    var items = categoryMenuItems(state.homeRows);
    if (!items.length) {
      toast('而家冇分類行可以跳', 3500);
      return;
    }
    closeCategoryMenu(true);
    state.catMenuItems = items;
    state.catMenuIndex = 0;
    items.forEach(function (it, i) {
      if (it.row === state.homeRow && state.homeArea === 'rows')
        state.catMenuIndex = i;
    });
    var el = document.createElement('div');
    el.id = 'catmenu';
    el.innerHTML = '<div class="catmenu-panel">' +
      '<div class="catmenu-head"><span class="catmenu-title">分類</span>' +
      '<span class="catmenu-hint">方向鍵揀　OK 跳去嗰行　' +
      '快進／快退鍵跳頁　CH+/CH− 跳頁　返回鍵關閉</span></div>' +
      '<div class="catmenu-window"><div class="catmenu-grid" ' +
      'id="catmenu-grid">' +
      items.map(function (it, i) {
        return '<div class="catitem" data-i="' + i + '">' +
          '<span class="catitem-title">' + esc(it.title) + '</span>' +
          (it.row === state.homeRow && state.homeArea === 'rows'
            ? '<span class="catitem-here">目前</span>' : '') +
          '<span class="catitem-count">' + it.count + ' 套</span></div>';
      }).join('') + '</div></div></div>';
    document.body.appendChild(el);
    state.catMenuOpen = true;
    el.onclick = function (e) {
      if (e.target === el) closeCategoryMenu();
    };
    el.querySelectorAll('.catitem').forEach(function (itemEl) {
      itemEl.onclick = function () {
        state.catMenuIndex = +itemEl.getAttribute('data-i');
        jumpToCategoryRow();
      };
      itemEl.onmouseenter = function () {
        state.catMenuIndex = +itemEl.getAttribute('data-i');
        paintCategoryMenu();
      };
    });
    state.keyHandler = categoryMenuKeys;
    paintCategoryMenu();
  }
  function paintCategoryMenu() {
    var el = document.getElementById('catmenu');
    if (!el) return;
    el.querySelectorAll('.catitem').forEach(function (itemEl, i) {
      itemEl.classList.toggle('focus', i === state.catMenuIndex);
    });
    var grid = document.getElementById('catmenu-grid');
    if (grid) grid.style.transform = 'translateY(' +
      (-categoryMenuScrollRow(state.catMenuIndex,
        state.catMenuItems.length) * CAT_MENU_ROW_H) + 'px)';
  }
  function closeCategoryMenu(silent) {
    var el = document.getElementById('catmenu');
    if (el && el.parentNode) el.parentNode.removeChild(el);
    var wasOpen = state.catMenuOpen;
    state.catMenuOpen = false;
    state.catMenuItems = [];
    if (!silent && wasOpen) {
      state.keyHandler = homeKeys;
      paintHomeFocus();
    }
  }
  function jumpToCategoryRow() {
    var it = state.catMenuItems[state.catMenuIndex];
    if (!it) { closeCategoryMenu(); return; }
    var row = Math.max(0,
      Math.min(state.homeRows.length - 1, it.row));
    closeCategoryMenu(true);
    state.homeRow = row;
    state.homeCol = 0;
    state.homeArea = 'rows';
    state.headerFocus = -1;
    state.keyHandler = homeKeys;
    paintHomeFocus();
  }
  function categoryMenuKeys(key) {
    if (key === 'back') { closeCategoryMenu(); return; }
    if (key === 'ok') { jumpToCategoryRow(); return; }
    var next = categoryMenuMove(state.catMenuIndex,
      state.catMenuItems.length, key);
    if (next !== state.catMenuIndex) {
      state.catMenuIndex = next;
      paintCategoryMenu();
    }
  }

  /* ----- detail page ----- */
  function openDetail(entry) {
    state.detail = entry;
    var start = detailStartFocus(entry, resumeStore(),
      entry.key ? detailFocusJson.get()[entry.key] : null);
    state.detailSeason = start ? start.season
      : ((entry.seasonList || [])[0] != null ? entry.seasonList[0] : 1);
    state.detailTab = Math.max(0,
      (entry.seasonList || []).indexOf(state.detailSeason));
    state.detailEp = start ? start.epIndex : 0;
    state.detailArea = entry.type === 'series' ? 'eps' : 'play';
    queueMeta(entry);
    ensureSeasonMeta(entry, state.detailSeason);
    renderDetail();
  }
  function watchlistBtnLabel(entry) {
    return isInWatchlist(watchlistStore(), entry.key)
      ? '✓ 已加入我的片單（藍色鍵移除）'
      : '＋ 加入我的片單（藍色鍵）';
  }
  function renderDetail(keepFocus) {
    var entry = state.detail;
    if (!entry) { renderHome(); return; }
    state.screen = 'detail';
    var meta = metaFor(entry) || {};
    var backdrop = meta.backdrop || posterFor(entry, meta) || '';
    var infoBits = [];
    if (entry.year || meta.year) infoBits.push(entry.year || meta.year);
    if (entry.edition) infoBits.push(entry.edition);
    if (meta.rating) infoBits.push('★ ' + meta.rating);
    if (Array.isArray(meta.genres) && meta.genres.length)
      infoBits.push(meta.genres.join(' / '));
    if (entry.type === 'series')
      infoBits.push(seasonCountLabel(entry));
    var planItem = entry.item ||
      (entry.episodes[0] && entry.episodes[0].item);
    var dPlan = planItem
      ? playbackPlan(planItem, global.__PLATFORM || '') : null;
    if (dPlan && dPlan.label) infoBits.push(dPlan.label);
    if (state.accounts.length > 1 && entry.accounts &&
        entry.accounts.length)
      infoBits.push('來源：' + entry.accounts.join(' + '));
    var body = '';
    if (entry.type === 'series') {
      var tabStore = resumeStore();
      var tabs = entry.seasonList.map(function (sn, i) {
        /* watched count per season (v1.9.0): only when some episode
           is done, so untouched shows render exactly as before;
           a fully-watched season gets a tick instead of n/n */
        var seasonEps = entry.seasons[sn] || [];
        var doneCount = seasonEps.filter(function (r) {
          return watchedState(findResume(tabStore, r.item)).kind ===
            'done';
        }).length;
        var doneLabel = !doneCount ? ''
          : doneCount >= seasonEps.length ? ' ✓'
          : ' ' + doneCount + '/' + seasonEps.length;
        return '<span class="stab' + (sn === state.detailSeason ? ' active' : '') +
          '" data-tab="' + i + '">' + esc(seasonLabel(sn) + doneLabel) +
          '</span>';
      }).join('');
      var store = resumeStore();
      var eps = (entry.seasons[state.detailSeason] || []).map(function (r, i) {
        var epMeta = meta.episodes &&
          meta.episodes[episodeMetaKey(r.season, r.episode)];
        var name = (epMeta && epMeta.name) || '';
        var resume = findResume(store, r.item);
        var watched = watchedState(resume);
        var pct = watched.kind === 'progress' ? watched.pct : 0;
        var isDone = watched.kind === 'done';
        var label = r.episode > 9999 && r.airDate ? r.airDate
          : ((r.label && !r.airDate) ? r.label
             : '第 ' + r.episode + ' 集');
        var epSummary = (epMeta && epMeta.summary) || '';
        var epBits = [fmtSize(r.item.size)];
        if (r.airDate) epBits.push(r.airDate);
        else if (epMeta && epMeta.airDate) epBits.push(epMeta.airDate);
        if (epMeta && epMeta.runtime) epBits.push(epMeta.runtime + ' 分鐘');
        var still = episodeStill(r, epMeta);
        return '<div class="eprow" data-ep="' + i + '">' +
          (still
            ? '<div class="epstill" data-still="' + esc(still) + '">' +
              '<span class="epbadge">' + r.episode + '</span>' +
              (isDone ? '<span class="epdone">✓</span>' : '') +
              (pct ? '<div class="progress"><i style="width:' + pct +
                '%"></i></div>' : '') + '</div>'
            : '<div class="epstill epnum">' + r.episode +
              (isDone ? '<span class="epdone">✓</span>' : '') +
              '</div>') +
          '<div class="epmain"><div class="epname">' + esc(label) +
          (name ? '　' + esc(name) : '') + '</div>' +
          '<div class="epmeta">' + esc(epBits.join('　·　')) +
          (isDone ? '　·　<span class="done-label">✓ 已睇完</span>'
           : pct ? '　·　<span class="warn">睇咗 ' + pct + '%</span>' : '') +
          '</div>' +
          (epSummary ? '<div class="epsummary">' + esc(epSummary) + '</div>' : '') +
          '</div><div class="epplay">▶</div></div>';
      }).join('');
      body = '<div class="stabs">' + tabs +
        '<span class="btn" id="btn-watchlist">' + watchlistBtnLabel(entry) +
        '</span></div>' +
        '<div class="detail-hint">▲▼ 揀集　◀ ▶ 跳 ' + DETAIL_EP_PAGE +
        ' 集　數字鍵跳集' +
        (((entry.seasons[state.detailSeason] || []).length >
            DETAIL_EP_CHANNEL_PAGE)
          ? '　CH+/CH− 跳 50 集' : '') +
        ((entry.seasonList || []).length > DETAIL_TAB_PAGE
          ? '　快進／快退鍵跳季' : '') +
        '　藍色鍵片單</div>' +
        '<div id="epwrap"><div id="eplist">' + eps + '</div></div>';
    } else {
      var movieWatched = watchedState(
        entry.item ? findResume(resumeStore(), entry.item) : null);
      if (movieWatched.kind === 'done') infoBits.push('✓ 已睇完');
      else if (movieWatched.kind === 'progress')
        infoBits.push('睇咗 ' + movieWatched.pct + '%');
      body = '<div class="stabs"><span class="btn" id="btn-play">' +
        (movieWatched.kind === 'done' ? '▶ 再睇一次'
         : movieWatched.kind === 'progress' ? '▶ 繼續播放' : '▶ 播放') +
        '</span>' +
        '<span class="btn" id="btn-watchlist">' + watchlistBtnLabel(entry) +
        '</span></div>';
    }
    root.innerHTML = '<div class="detail-screen">' +
      (backdrop ? '<div class="backdrop" style="background-image:url(\'' +
        esc(backdrop).replace(/'/g, '%27') + '\')"></div>' : '') +
      '<div class="detail-shade"></div><div class="screen detail-inner">' +
      '<div class="detail-info"><h1>' +
      esc(displayTitles(entry, meta).title) + '</h1>' +
      (displayTitles(entry, meta).subtitle
        ? '<div class="detail-orig">' +
          esc(displayTitles(entry, meta).subtitle) + '</div>' : '') +
      '<div class="detail-meta">' + esc(infoBits.join('　·　')) + '</div>' +
      (meta.summary
        ? '<div class="detail-summary">' + esc(meta.summary) + '</div>' : '') +
      '</div>' + body + '</div></div>';
    var tabEls = Array.prototype.slice.call(
      root.querySelectorAll('.stab'));
    var epEls = Array.prototype.slice.call(
      root.querySelectorAll('.eprow'));
    var stillEls = {};
    root.querySelectorAll('.epstill[data-still]').forEach(function (el) {
      var row = el.parentNode;
      if (row) stillEls[row.getAttribute('data-ep')] = el;
    });
    state.detailFocusEls = { tabs: tabEls, eps: epEls,
      stills: stillEls, epCount: epEls.length,
      play: document.getElementById('btn-play'),
      watchlist: document.getElementById('btn-watchlist') };
    state.detailFocusPrev = '';
    tabEls.forEach(function (el) {
      el.onclick = function () {
        state.detailTab = +el.getAttribute('data-tab');
        state.detailSeason = entry.seasonList[state.detailTab];
        state.detailEp = 0; state.detailArea = 'tabs';
        ensureSeasonMeta(entry, state.detailSeason);
        renderDetail(true);
      };
    });
    epEls.forEach(function (el) {
      el.onclick = function () {
        state.detailEp = +el.getAttribute('data-ep');
        state.detailArea = 'eps'; paintDetailFocus(); playDetailEpisode();
      };
      el.onmouseenter = function () {
        state.detailEp = +el.getAttribute('data-ep');
        state.detailArea = 'eps'; paintDetailFocus();
        rememberCurrentDetailFocus();
      };
    });
    var playBtn = document.getElementById('btn-play');
    if (playBtn) {
      playBtn.onclick = function () {
        state.detailArea = 'play'; paintDetailFocus(); playDetailMovie();
      };
      playBtn.onmouseenter = function () {
        state.detailArea = 'play'; paintDetailFocus();
      };
    }
    var wlBtn = document.getElementById('btn-watchlist');
    if (wlBtn) {
      wlBtn.onclick = function () {
        state.detailArea = 'watchlist';
        toggleWatchlistEntry(entry); renderDetail(true);
      };
      wlBtn.onmouseenter = function () {
        state.detailArea = 'watchlist'; paintDetailFocus();
      };
    }
    state.keyHandler = detailKeys;
    paintDetailFocus();
  }
  function detailFocusEl(key) {
    var els = state.detailFocusEls;
    if (!els || !key) return null;
    if (key.indexOf('tab:') === 0) return els.tabs[+key.slice(4)] || null;
    if (key.indexOf('ep:') === 0) return els.eps[+key.slice(3)] || null;
    return els[key] || null;   /* 'play' / 'watchlist' */
  }
  /* Load episode stills only inside the focus window
     (episodeStillRange); each still loads at most once per render
     (has-still marks it done). Cached elements only. */
  function hydrateDetailStills() {
    var els = state.detailFocusEls;
    if (!els) return;
    var range = episodeStillRange(state.detailEp, els.epCount);
    if (!range) return;
    for (var i = range.from; i <= range.to; i++) {
      var el = els.stills[i];
      if (!el || el.classList.contains('has-still')) continue;
      var url = el.getAttribute('data-still');
      if (!url) continue;
      el.style.backgroundImage =
        "url('" + url.replace(/'/g, '%27') + "')";
      el.classList.add('has-still');
    }
  }
  function paintDetailFocus() {
    var next = state.detailArea === 'tabs'
      ? 'tab:' + state.detailTab
      : state.detailArea === 'eps' ? 'ep:' + state.detailEp
      : state.detailArea;   /* 'play' / 'watchlist' */
    var change = focusChange(state.detailFocusPrev, next);
    var offEl = detailFocusEl(change.off);
    if (offEl) offEl.classList.remove('focus');
    var onEl = detailFocusEl(change.on);
    if (onEl) onEl.classList.add('focus');
    state.detailFocusPrev = next;
    var list = document.getElementById('eplist');
    if (list) list.style.transform =
      'translateY(' + (-Math.max(0, state.detailEp - 1) * 164) + 'px)';
    hydrateDetailStills();
  }
  function jumpToEpisode(typed) {
    var entry = state.detail;
    var eps = entry && entry.type === 'series'
      ? (entry.seasons[state.detailSeason] || []) : [];
    var idx = episodeJumpIndex(eps, typed);
    if (idx < 0) return;
    state.detailArea = 'eps';
    state.detailEp = idx;
    paintDetailFocus();
    rememberCurrentDetailFocus();
    toast(episodeJumpToast(eps, typed), 3000);
  }
  var detailJumpTimer = null;
  function detailKeys(key) {
    var entry = state.detail;
    /* digit jump (v1.10.18): intercept before back/blue so a
       pending jump can be cancelled/committed; other keys
       cancel it and fall through to their normal job */
    if (entry && entry.type === 'series') {
      var jump = episodeJumpStep(state.detailJumpBuffer || '', key);
      if (jump.action === 'commit' || jump.action === 'cancel') {
        clearTimeout(detailJumpTimer); detailJumpTimer = null;
        state.detailJumpBuffer = '';
        if (jump.action === 'commit') { jumpToEpisode(jump.typed); return; }
        if (!jump.proceed) return;
      } else if (isDigitKey(key)) {
        state.detailJumpBuffer = jump.buffer;
        toast('跳去第 ' + (+jump.buffer) +
          ' 集…（繼續撳數字，或者撳 OK 即跳）', 1600);
        clearTimeout(detailJumpTimer);
        detailJumpTimer = setTimeout(function () {
          var buf = state.detailJumpBuffer;
          state.detailJumpBuffer = ''; detailJumpTimer = null;
          if (buf && state.screen === 'detail' &&
              state.detail === entry) jumpToEpisode(+buf);
        }, 1100);
        return;
      }
    }
    if (key === 'back') { flushDetailFocus(); renderHome(); return; }
    if (key === 'blue') {
      toggleWatchlistEntry(entry); renderDetail(true); return;
    }
    var eps = entry.type === 'series'
      ? (entry.seasons[state.detailSeason] || []) : [];
    var nav = detailNav({ type: entry.type, area: state.detailArea,
      tab: state.detailTab,
      tabCount: (entry.seasonList || []).length,
      ep: state.detailEp, epCount: eps.length }, key);
    state.detailArea = nav.area;
    state.detailTab = nav.tab;
    state.detailEp = nav.ep;
    if (nav.action === 'season') {
      state.detailSeason = entry.seasonList[state.detailTab];
      ensureSeasonMeta(entry, state.detailSeason);
      renderDetail(true);
      return;
    }
    if (nav.action === 'watchlist') {
      toggleWatchlistEntry(entry); renderDetail(true); return;
    }
    if (nav.action === 'play') {
      if (entry.type === 'series') playDetailEpisode();
      else playDetailMovie();
      return;
    }
    if (!nav.changed) return;
    paintDetailFocus();
    if (state.detailArea === 'eps') rememberCurrentDetailFocus();
  }
  function playDetailEpisode() {
    var entry = state.detail;
    var rec = (entry.seasons[state.detailSeason] || [])[state.detailEp];
    if (!rec) return;
    rememberDetailFocus(entry, rec, true);
    state.siblings = (entry.seasons[state.detailSeason] || [])
      .map(function (r) { return r.item; }).concat(state.subtitles);
    playVideo(rec.item, 'detail', playerCtxForEntry(entry, rec));
  }
  function playDetailMovie() {
    if (!state.detail.item) return;
    state.siblings = state.subtitles;
    playVideo(state.detail.item, 'detail',
      playerCtxForEntry(state.detail, null));
  }

  /* ----- folder browsing (fallback view) ----- */
  function folderAccount() {
    var cur = state.stack[state.stack.length - 1];
    return (cur && accountById(cur.accountId)) ||
      accountById(state.folderAccountId) || primaryAccount();
  }
  function openFoldersRoot() {
    var acct = accountById(state.folderAccountId) || primaryAccount();
    state.folderAccountId = acct ? acct.id : '';
    state.stack = [{ id: null, name: acct ? (acct.name || 'OneDrive')
                                        : 'OneDrive',
                     accountId: acct ? acct.id : '' }];
    state.view = 'folders'; state.searchMode = false;
    loadCurrent();
  }
  function openFolder(id, name, reset) {
    if (reset) state.stack = [];
    var acct = folderAccount();
    state.stack.push({ id: id, name: name,
                       accountId: acct ? acct.id : '' });
    state.searchMode = false;
    state.view = 'folders';
    loadCurrent();
  }
  function loadCurrent() {
    state.screen = 'library';
    if (!state.stack.length) state.stack = [{ id: null, name: 'OneDrive' }];
    var cur = state.stack[state.stack.length - 1];
    var acct = folderAccount();
    renderLibraryShell('載入中…');
    fetchAll(childrenUrl(cur.id), 2000, acct).then(function (items) {
      tagAccountItems(items, acct);
      state.siblings = items;
      state.items = visibleItems(items);
      state.focus = 0; state.headerFocus = -1;
      renderLibrary();   /* empty folder shows its own panel (v1.7.2) */
    }).catch(function (e) { libraryError(e); });
  }
  function libraryError(e, acct) {
    if (String(e && e.message) === 'no-refresh' ||
        String(e && e.message) === 'refresh-failed') {
      if (acct) acct.error = '登入已失效';
      if (state.accounts.length) {
        /* enter home on cache, mark invalid in settings, no login
           popup — even when this was the only account */
        if (!state.library) applyLibrary();
        toast((acct ? acct.name + ' ' : '') +
          '登入已失效，片庫快取照常睇；去「設定」重新加入嗰個帳戶',
          7000);
        renderHome();
      } else startDeviceLogin();
      return;
    }
    state.screen = 'library';
    renderLibraryShell('載入失敗：' + esc(e && e.message || e) +
      '。撳 OK 重試，返回鍵上一層。');
    state.keyHandler = function (key) {
      if (key === 'ok') loadCurrent();
      else if (key === 'back') goBack();
    };
  }
  function pathText() {
    return state.stack.map(function (s) { return s.name; }).join('  ›  ');
  }
  function headerHtml() {
    return '<div class="head"><h1>OneDrive 片庫</h1>' +
      '<div class="path">' + esc(state.searchMode ? '搜尋結果' : pathText()) + '</div>' +
      '<div class="spacer"></div>' +
      '<span class="hbtn" data-h="home">片庫</span>' +
      (state.accounts.length > 1
        ? '<span class="hbtn" data-h="account">帳戶：' +
          esc((folderAccount() || {}).name || '') + '</span>' : '') +
      '<span class="hbtn" data-h="search">搜尋</span>' +
      '<span class="hbtn" data-h="refresh">重新整理</span>' +
      '<span class="hbtn" data-h="settings">設定</span></div>';
  }
  function renderLibraryShell(status) {
    root.innerHTML = '<div class="screen">' + headerHtml() +
      '<div id="status">' + status + '</div></div>';
    wireHeader();
  }
  function renderLibrary() {
    if (!state.items.length) {
      /* persistent empty state + visible header focus (v1.7.2),
         instead of a blank grid and a vanishing toast */
      var empty = libraryEmptyState(state.searchMode,
        state.stack.length, state.accounts.length);
      if (state.headerFocus < 0) state.headerFocus = empty.focusIndex;
      root.innerHTML = '<div class="screen">' + headerHtml() +
        '<div class="empty-state"><div class="empty-icon">▶</div>' +
        '<div class="empty-title">' + esc(empty.title) + '</div>' +
        '<div class="empty-hint">' + esc(empty.hint) + '</div>' +
        '</div></div>';
      wireHeader();
      paintFocus();
      state.keyHandler = libraryKeys;
      return;
    }
    var store = resumeStore();
    var tiles = state.items.map(function (it, i) {
      var x = (i % COLS) * TILE_W, y = Math.floor(i / COLS) * TILE_H;
      var thumb = thumbUrl(it);
      var inner = it.folder
        ? '<div class="thumb">🗂</div>'
        : (thumb ? '<div class="thumb" data-thumb="' + esc(thumb) +
             '">▶</div>'
                 : '<div class="thumb">▶</div>');
      var meta = it.folder
        ? ((it.folder.childCount != null ? it.folder.childCount + ' 項' : '資料夾'))
        : fmtSize(it.size) + '　' + fmtDate(it.lastModifiedDateTime) +
          '　' + (containerExt(it) || extOf(it.name)).toUpperCase();
      var badge = '', prog = '';
      var res = findResume(store, it);
      if (!it.folder && res) {
        var gridWatched = watchedState(res);
        if (gridWatched.kind === 'done')
          badge = '<div class="badge done-badge">✓ 已睇完</div>';
        else if (gridWatched.kind === 'progress' &&
                 gridWatched.pct > 0) {
          badge = '<div class="badge">睇咗 ' + gridWatched.pct +
            '%</div>';
          prog = '<div class="progress"><i style="width:' +
            gridWatched.pct + '%"></i></div>';
        }
      }
      return '<div class="tile" data-i="' + i + '" style="left:' + x +
        'px;top:' + y + 'px">' + inner + badge +
        '<div class="name">' + esc(it.name) + '</div>' +
        '<div class="meta">' + esc(meta) + '</div>' + prog + '</div>';
    }).join('');
    root.innerHTML = '<div class="screen">' + headerHtml() +
      '<div id="gridwrap"><div id="grid">' + tiles + '</div></div></div>';
    wireHeader();
    var grid = document.getElementById('grid');
    state.gridEl = grid; state.gridTileEls = []; state.gridThumbEls = [];
    state.gridFocusPrev = -1;
    grid.querySelectorAll('.tile').forEach(function (el) {
      state.gridTileEls.push(el);
      state.gridThumbEls.push(el.querySelector('.thumb[data-thumb]'));
      el.onclick = function () {
        state.focus = +el.getAttribute('data-i');
        state.headerFocus = -1; paintFocus(); activate();
      };
      el.onmouseenter = function () {
        state.focus = +el.getAttribute('data-i');
        state.headerFocus = -1; paintFocus();
      };
    });
    paintFocus();
    state.keyHandler = libraryKeys;
  }
  function wireHeader() {
    root.querySelectorAll('.hbtn').forEach(function (el, i) {
      el.onclick = function () { headerAction(el.getAttribute('data-h')); };
      el.onmouseenter = function () {
        state.headerFocus = i;
        if (state.screen === 'home') paintHomeFocus(); else paintFocus();
      };
    });
  }
  function paintFocus() {
    root.querySelectorAll('.hbtn').forEach(function (el, i) {
      el.classList.toggle('focus', state.headerFocus === i);
    });
    var grid = document.getElementById('grid');
    if (!grid) return;
    /* cached tiles (v1.10.3): only prev/next focus toggles, no
       full-grid scan per press; rebuild cache if grid is new */
    if (state.gridEl !== grid || !state.gridTileEls) {
      state.gridEl = grid; state.gridTileEls = [];
      state.gridThumbEls = []; state.gridFocusPrev = -1;
      grid.querySelectorAll('.tile').forEach(function (el) {
        state.gridTileEls.push(el);
        state.gridThumbEls.push(el.querySelector('.thumb[data-thumb]'));
      });
    }
    var prev = state.gridTileEls[state.gridFocusPrev];
    if (prev) prev.classList.remove('focus');
    var cur = state.headerFocus < 0
      ? state.gridTileEls[state.focus] : null;
    if (cur) cur.classList.add('focus');
    state.gridFocusPrev = cur ? state.focus : -1;
    var row = Math.floor(state.focus / COLS);
    var viewRows = 3;
    var offset = Math.max(0, (row - (viewRows - 1)) * TILE_H);
    grid.style.transform = 'translateY(' + (-offset) + 'px)';
    hydrateGridThumbs();
  }
  /* Load folder-grid thumbnails only inside gridThumbRange;
     each tile loads at most once per render (data-thumb removed). */
  function hydrateGridThumbs() {
    if (!state.gridThumbEls) return;
    var range = gridThumbRange(state.focus,
      state.gridThumbEls.length, COLS);
    if (!range) return;
    for (var i = range.from; i <= range.to; i++) {
      var el = state.gridThumbEls[i];
      if (!el) continue;
      var url = el.getAttribute('data-thumb');
      if (!url) continue;
      el.removeAttribute('data-thumb');
      el.textContent = '';
      el.style.backgroundImage =
        "url('" + url.replace(/'/g, '%27') + "')";
    }
  }
  function headerAction(which) {
    if (which !== 'search') state.homeSearch = '';
    if (which === 'home') {
      if (state.scanned) renderHome(); else scanAndShowHome();
    } else if (which === 'rescan') scanAndShowHome(true);
    else if (which === 'folders') {
      openFoldersRoot();
    } else if (which === 'account') {
      var idx = 0;
      state.accounts.forEach(function (a, i) {
        if (a.id === state.folderAccountId) idx = i;
      });
      var next = state.accounts[(idx + 1) % state.accounts.length];
      state.folderAccountId = next ? next.id : '';
      openFoldersRoot();
    } else if (which === 'refresh') {
      if (state.searchMode) { openFoldersRoot(); return; }
      loadCurrent();
    } else if (which === 'search') showSearch();
    else if (which === 'categories') {
      /* from search results the menu is the way back to the full
         row list: rebuild home first, then open over it (v1.9.5) */
      renderHome();
      openCategoryMenu();
    }
    else if (which === 'settings') showSettings();
  }
  function libraryKeys(key) {
    if (key === 'back') { goBack(); return; }
    if (state.headerFocus >= 0) {
      var btns = root.querySelectorAll('.hbtn');
      if (key === 'left') state.headerFocus = Math.max(0, state.headerFocus - 1);
      else if (key === 'right')
        state.headerFocus = Math.min(btns.length - 1, state.headerFocus + 1);
      else if (key === 'down' && state.items.length)
        state.headerFocus = -1;
      /* empty grid: down stays on the header — never drop focus
         onto a tile that does not exist (v1.7.2) */
      else if (key === 'ok') {
        headerAction(btns[state.headerFocus].getAttribute('data-h'));
        return;
      }
      paintFocus(); return;
    }
    if (!state.items.length) {
      state.headerFocus = libraryEmptyState(state.searchMode,
        state.stack.length, state.accounts.length).focusIndex;
      paintFocus(); return;
    }
    if (key === 'up' && state.focus < COLS) { state.headerFocus = 0; paintFocus(); return; }
    if (key === 'ok') { activate(); return; }
    var next = gridMove(state.focus, state.items.length, COLS, key);
    if (next !== state.focus) { state.focus = next; paintFocus(); }
  }
  function activate() {
    var it = state.items[state.focus];
    if (!it) return;
    if (it.folder) openFolder(it.id, it.name);
    else playVideo(it, state.searchMode ? 'search' : 'folders');
  }
  function goBack() {
    if (state.searchMode) {
      state.searchMode = false;
      if (state.searchReturn === 'home' && state.scanned) renderHome();
      else openFoldersRoot();
      return;
    }
    if (state.stack.length > 1) { state.stack.pop(); loadCurrent(); }
    else if (state.scanned) renderHome();
    /* at root with no scan: let webOS handle back (exit app) */
  }

  function showSearch() {
    state.searchReturn = state.screen === 'home' ? 'home' : 'folders';
    state.screen = 'search';
    root.innerHTML = '<div class="screen"><h1>搜尋影片</h1>' +
      '<div class="sub">輸入片名一部分就得，簡繁體都得；' +
      '可以打多個關鍵字（例如：韓國 綜藝）。' +
      (state.accounts.length > 1
        ? '同時搜尋 ' + state.accounts.length + ' 個帳戶嘅片庫。'
        : '') + '</div>' +
      '<div class="card"><input id="q" type="text" autocomplete="off" placeholder="例如：2026 旅行">' +
      '<div><span class="btn" id="btn-go">搜尋</span>' +
      '<span class="btn" id="btn-back">返回</span></div></div></div>';
    var input = document.getElementById('q');
    var btns = [input, document.getElementById('btn-go'),
                document.getElementById('btn-back')], fi = 0;
    function paint() { btns.forEach(function (el, i) {
      el.classList.toggle('focus', i === fi); }); }
    paint();
    function back() {
      if (state.searchReturn === 'home' && state.scanned) renderHome();
      else loadCurrent();
    }
    function go() {
      var q = input.value.trim();
      if (!q) { toast('先輸入關鍵字'); return; }
      /* Local library first: instant, poster rows, TMDB Chinese names
         searchable. Graph search only when no library is scanned yet
         (folder mode), since it proved unreliable on a real account. */
      if (state.library && state.library.all.length) {
        state.homeSearch = q;
        state.homeRow = 0; state.homeCol = 0;
        state.homeArea = 'rows'; state.headerFocus = -1;
        state.searchMode = false;
        renderHome();
        if (!state.homeRows[0].items.length)
          toast('片庫搵唔到「' + q + '」；新上傳嘅片等同步完或者' +
            '撳「重新掃描」再搜', 6000);
        return;
      }
      state.screen = 'library'; state.searchMode = true;
      renderLibraryShell('搜尋「' + esc(q) + '」中…');
      var failed = [];
      Promise.all(state.accounts.map(function (acct) {
        return fetchAll(searchQueryUrl(q), 2000, acct)
          .then(function (items) { return tagAccountItems(items, acct); })
          .catch(function () { failed.push(acct.name); return []; });
      })).then(function (perAccount) {
        var items = [];
        perAccount.forEach(function (list) { items = items.concat(list); });
        state.siblings = items;
        state.items = visibleItems(items);
        state.focus = 0; state.headerFocus = -1;
        renderLibrary();
        if (failed.length && state.accounts.length > 1)
          toast(failed.join('、') + ' 搜尋失敗（可能登入失效）', 5000);
        /* no hits: persistent empty panel, no toast (v1.7.2) */
      });
    }
    document.getElementById('btn-go').onclick = go;
    document.getElementById('btn-back').onclick = back;
    input.onclick = function () { fi = 0; paint(); };
    state.keyHandler = function (key) {
      if (key === 'back') { back(); return; }
      if (key === 'down' || key === 'right') fi = Math.min(2, fi + 1);
      else if (key === 'up' || key === 'left') fi = Math.max(0, fi - 1);
      else if (key === 'ok') {
        if (fi === 0) input.focus();
        else if (fi === 1) go();
        else back();
        return;
      } else return;
      paint();
    };
  }

  function showSettings(focusAction) {
    var returnScreen = state.screen;
    state.screen = 'settings';
    var acctRows = state.accounts.map(function (a) {
      return '<div class="sub" style="margin:8px 0 0">' +
        esc(a.name || '（未知帳戶）') + '・' + a.videos.length + ' 條片' +
        (a.error ? '・<span class="warn">' + esc(a.error) +
          '（重新加入同一帳戶即可修復）</span>' : '') +
        ' <span class="btn" data-a="remove:' + esc(a.id) +
        '">移除呢個帳戶</span></div>';
    }).join('');
    root.innerHTML = '<div class="screen settings-screen"><h1>設定</h1>' +
      '<div class="card settings-scroll" id="settings-scroll">' +
      '<div class="sub" style="margin:0">OneDrive 帳戶（' +
      state.accounts.length + ' 個，片庫合併顯示）</div>' + acctRows +
      '<div><span class="btn" data-a="addaccount">＋ 新增帳戶</span></div>' +
      '<div class="sub" style="margin:10px 0 0">' +
      esc(accountDiagText(loadAccounts.diag)) + '</div>' +
      '<div class="sub" style="margin:10px 0 0">自動跳過片頭：<b>' +
      (autoSkipIntroEnabled() ? '開' : '關') + '</b>（已學 ' +
      Object.keys(introStore()).length + ' 套劇）' +
      ' <span class="btn" data-a="toggleintro">開／關自動跳片頭</span>' +
      '<span class="btn" data-a="clearintro">清除已學片頭</span></div>' +
      '<div class="sub" style="margin:10px 0 0">自動下一集：<b>' +
      (autoNextOn() ? '開' : '關') +
      '</b>（關閉後播完只顯示下一集卡，唔會自動播，瞓著唔怕一路播落去）' +
      ' <span class="btn" data-a="togglenext">開／關自動下一集</span></div>' +
      '<div class="sub" style="margin:10px 0 0">我的片單：' +
      Object.keys(watchlistStore()).length + ' 套（主頁／詳情頁／播放時撳藍色鍵加入或移除）' +
      ' <span class="btn" data-a="clearwatchlist">清除我的片單</span></div>' +
      '<div class="sub" style="margin:14px 0 0">Client ID：' +
      esc(state.clientId || '未設定') + '</div>' +
      '<div class="sub" style="margin-top:26px">TMDB Key 狀態：' +
      (state.tmdbKey ? '<b>已設定</b>' : '<b>未設定</b>') +
      '<br>tmdb-key.txt 匯入結果：' + esc(keyStatus()) +
      '<br>TMDB 連線測試：' +
      esc(localStorage.getItem(LS.tmdbTest) || '未測試') +
      '</div><div><span class="btn" data-a="togglediag">' +
      '技術診斷（撳開／收起）</span></div>' +
      '<div class="sub diag-text hidden" id="settings-diag">' +
      'TMDB 診斷：' +
      esc(localStorage.getItem(LS.tmdbDiag) || '未搜尋過') +
      '<br>最近錯誤：' +
      esc(localStorage.getItem(LS.lastCrash) || '無記錄') +
      (state.libraryCacheError
        ? '<br><span class="warn">片庫快取儲存空間不足，' +
          '今次開 app 要重新掃描</span>' : '') +
      '<br>TMDB 封面/簡介：' +
      '。免費申請：themoviedb.org 註冊 → 設定 → API → 申請 API Key，' +
      '將 Key 貼喺下面儲存，封面同每集簡介就會自動搵。' +
      'Key 只儲喺電視，唔會傳去其他地方。冇 Key 都用到，會用後備資料庫。<br>' +
      '<b>唔想喺電視打 Key：</b>喺手機/電腦開 OneDrive，喺根目錄新增一個 ' +
      'tmdb-key.txt，將 Key 貼入去儲存，返電視撳「重新掃描」，' +
      'app 會自動讀取。讀取後嗰個檔案可以自己刪走。</div>' +
      '<input id="tmdb" type="text" autocomplete="off" ' +
      'placeholder="貼上 TMDB API Key（v3 Key 或 v4 讀取權杖）" value="">' +
      '<div><span class="btn" data-a="savetmdb">儲存 TMDB Key</span>' +
      '<span class="btn" data-a="cleartmdb">清除 TMDB Key</span>' +
      '<span class="btn" data-a="testtmdb">測試 TMDB 連線</span>' +
      '<span class="btn" data-a="refetchmeta">重新搵封面</span></div>' +
      '<div><span class="btn" data-a="back">返回片庫</span>' +
      '<span class="btn" data-a="logout">登出全部帳戶</span>' +
      '<span class="btn" data-a="client">更改 Client ID</span>' +
      '<span class="btn" data-a="clear">清除續播／已睇完紀錄</span>' +
       '</div>' +
      '<div class="sub">提示：電視播放器播 MKV/MP4（H.264/HEVC）冇問題；' +
      '如果條片音軌係 DTS，電視可能有畫冇聲——嗰啲片用 iPhone Infuse 睇，' +
      '或者轉做 AAC/AC3 音軌再上傳。</div></div></div>';
    var tmdbInput = document.getElementById('tmdb');
    /* focus order = on-screen order, input included where it
       sits; start focus via settingsStartFocus (v1.7.7) */
    var btns = Array.prototype.slice.call(
      root.querySelectorAll('.btn, #tmdb'));
    var fi = settingsStartFocus(btns.map(function (el) {
      return el.getAttribute('data-a') || '';
    }), focusAction);
    function paint() { btns.forEach(function (el, i) {
      el.classList.toggle('focus', i === fi); });
      var cur = btns[fi];
      if (cur && cur.scrollIntoView)
        try { cur.scrollIntoView({ block: 'nearest' }); } catch (e) {
          cur.scrollIntoView(false);
        } }
    paint();
    function back() {
      if (state.library && (returnScreen === 'home' || state.scanned ||
          state.accounts.length)) renderHome();
      else loadCurrent();
    }
    function act(a) {
      if (a === 'back') back();
      else if (a === 'addaccount') startDeviceLogin(true);
      else if (a && a.indexOf('remove:') === 0) {
        var rid = a.slice(7), gone = accountById(rid);
        state.accounts = state.accounts.filter(function (x) {
          return x.id !== rid;
        });
        try { localStorage.removeItem(LS.libraryPrefix + rid); } catch (e) {}
        try { localStorage.removeItem(libraryDeltaKey(rid)); } catch (e) {}
        saveAccounts();
        applyLibrary();
        toast('已移除帳戶' + (gone ? '：' + gone.name : ''), 4000);
        if (!state.accounts.length) startDeviceLogin();
        else showSettings(a);
      } else if (a === 'logout') {
        state.accounts.forEach(function (x) {
          try { localStorage.removeItem(LS.libraryPrefix + x.id); }
          catch (e) {}
          try { localStorage.removeItem(libraryDeltaKey(x.id)); }
          catch (e) {}
        });
        state.accounts = [];
        saveAccounts();
        state.scanned = false; state.library = null;
        toast('已登出全部帳戶'); startDeviceLogin();
      } else if (a === 'savetmdb') {
        var v = String(tmdbInput.value || '').trim();
        if (v.length < 16 || /\s/.test(v)) {
          toast('TMDB Key 格式唔啱，請貼完整嘅 Key'); return;
        }
        state.tmdbKey = v;
        localStorage.setItem(LS.tmdbKey, v);
        clearMetaCache();
        toast('TMDB Key 已儲存，重新搵封面同簡介中…', 5000);
        if (state.library) state.library.all.forEach(queueMeta);
        back();
      } else if (a === 'cleartmdb') {
        state.tmdbKey = '';
        localStorage.removeItem(LS.tmdbKey);
        clearMetaCache();
        toast('TMDB Key 已清除，改用後備資料庫');
        if (state.library) state.library.all.forEach(queueMeta);
        back();
      } else if (a === 'client') showSetup();
      else if (a === 'clear') {
        resumeJson.clear(); toast('續播紀錄已清除'); back();
      } else if (a === 'testtmdb') {
        toast('測試 TMDB 連線中…');
        testTmdb().then(function (msg) {
          toast('TMDB 測試：' + msg, 6000); showSettings(a);
        });
      } else if (a === 'toggleintro') {
        localStorage.setItem(LS.autoSkipIntro,
          autoSkipIntroEnabled() ? '0' : '1');
        toast('自動跳過片頭已' +
          (autoSkipIntroEnabled() ? '開啟' : '關閉'));
        showSettings(a);
      } else if (a === 'togglenext') {
        localStorage.setItem(LS.autoNext,
          autoNextOn() ? '0' : '1');
        toast('自動下一集已' + (autoNextOn() ? '開啟' : '關閉'));
        showSettings(a);
      } else if (a === 'clearintro') {
        localStorage.removeItem(LS.introSkip);
        toast('已清除所有已學片頭長度');
        showSettings(a);
      } else if (a === 'clearwatchlist') {
        watchlistJson.clear();
        toast('我的片單已清除');
        showSettings(a);
      } else if (a === 'togglediag') {
        var dg = document.getElementById('settings-diag');
        if (dg) dg.classList.toggle('hidden');
        paint();
      } else if (a === 'refetchmeta' || a === 'clearmeta') {
        clearMetaCache(); toast('重新搵封面同簡介中…');
        if (state.library) state.library.all.forEach(queueMeta);
        back();
      }
    }
    btns.forEach(function (el, i) {
      el.onclick = function () {
        fi = i; paint();
        if (el === tmdbInput) el.focus();
        else act(el.getAttribute('data-a'));
      };
      el.onmouseenter = function () { fi = i; paint(); };
    });
    state.keyHandler = function (key) {
      if (key === 'back') { back(); return; }
      if (key === 'right' || key === 'down') fi = Math.min(btns.length - 1, fi + 1);
      else if (key === 'left' || key === 'up') fi = Math.max(0, fi - 1);
      else if (key === 'ok') {
        if (btns[fi] === tmdbInput) tmdbInput.focus();
        else act(btns[fi].getAttribute('data-a'));
        return;
      }
      else return;
      paint();
    };
  }

  /* ----- player ----- */
  function freshDownloadUrl(item) {
    return graphGet(GRAPH + '/me/drive/items/' +
        encodeURIComponent(item.id), accountForItem(item))
      .then(function (j) { return j['@microsoft.graph.downloadUrl']; });
  }
  function playerCtxForEntry(entry, rec) {
    var meta = metaFor(entry) || {};
    var ctx = { title: displayTitles(entry, meta).title,
      type: entry.type, year: entry.year || meta.year,
      entry: entry, rec: rec || null };
    if (rec) {
      var epMeta = meta.episodes &&
        meta.episodes[episodeMetaKey(rec.season, rec.episode)];
      ctx.season = rec.season; ctx.episode = rec.episode;
      ctx.episodeLabel = rec.label || '';
      ctx.airDate = rec.airDate || (epMeta && epMeta.airDate) || '';
      ctx.episodeName = (epMeta && epMeta.name) || '';
    }
    return ctx;
  }
  function playerCtxFallback(item) {
    var p = parseFilename(item.name,
      item.parentReference && item.parentReference.path);
    var ctx = { title: p.folderTitle || p.title, type: p.type,
      year: p.year, season: p.season, episode: p.episode,
      episodeLabel: p.episodeLabel, airDate: p.airDate };
    /* if the library knows this item, prefer its localized metadata */
    if (state.library) state.library.all.forEach(function (e) {
      if (e.item && itemUid(e.item) === itemUid(item))
        ctx = playerCtxForEntry(e, null);
      e.episodes.forEach(function (r) {
        if (itemUid(r.item) === itemUid(item)) ctx = playerCtxForEntry(e, r);
      });
    });
    return ctx;
  }
  /* learned intro lengths, per series/season (see introKeyFor) */
  function introStore() {
    try { return JSON.parse(localStorage.getItem(LS.introSkip) || '{}'); }
    catch (e) { return {}; }
  }
  function saveIntroStore(store) {
    try { localStorage.setItem(LS.introSkip, JSON.stringify(store)); }
    catch (e) {}
  }
  function autoSkipIntroEnabled() {
    return localStorage.getItem(LS.autoSkipIntro) !== '0';
  }
  function autoNextOn() {
    return autoNextEnabled(localStorage.getItem(LS.autoNext));
  }
  function playVideo(item, returnTo, ctx) {
    var sessionId = state.playerSession.begin();
    function isCurrentPlayer() {
      return state.screen === 'player' &&
        state.playerSession.isCurrent(sessionId);
    }
    state.screen = 'player';
    state.returnTo = returnTo || 'folders';
    ctx = ctx || playerCtxFallback(item);
    var osdTitle = formatPlayerTitle(ctx);
    var nextRec = ctx.entry ? nextEpisodeRec(ctx.entry, item) : null;
    var nextTitle = nextRec
      ? formatPlayerTitle(playerCtxForEntry(ctx.entry, nextRec)) : '';
    var isSeries = !!(ctx.entry && hasEpisodeStructure(ctx.entry)) ||
      ctx.episode != null;
    var introKey = ctx.entry ? introKeyFor(ctx.entry, ctx.season) : '';
    var learnedIntro = introKey ? (introStore()[introKey] || 0) : 0;
    var card = nextRec
      ? nextEpisodeCard(ctx.entry, nextRec, metaFor(ctx.entry) || {})
      : null;
    root.innerHTML = '<div id="player"><video id="vid" autoplay></video>' +
      '<div id="buffering" class="hidden"><div class="spin"></div>' +
      '<div class="buf-text">載入中…</div></div>' +
      '<div id="skipintro" class="hidden">跳過片頭（黃色鍵）</div>' +
      (card ? '<div id="nextcard" class="hidden">' +
        (card.still ? '<div class="nc-still" style="background-image:url(\'' +
          esc(card.still).replace(/'/g, '%27') + '\')"></div>' : '') +
        '<div class="nc-body"><div class="nc-kicker" id="nc-kicker">' +
        '下一集</div><div class="nc-title">' + esc(card.title) + '</div>' +
        (card.summary ? '<div class="nc-summary">' +
          esc(card.summary) + '</div>' : '') +
        '<div class="nc-hint">OK 即播　返回鍵取消</div></div></div>' : '') +
      '<div id="osd"><div class="ptitle">' + esc(osdTitle) + '</div>' +
      (nextRec ? '<div class="pnext" id="pnext">下一集：' +
        esc(nextTitle) + '（綠色鍵跳去）</div>' : '') +
      '<div id="pinfo" class="hidden"></div>' +
      '<div id="bar"><i></i></div>' +
      '<div class="prow"><span class="ptime">載入中…</span>' +
      '<span class="phint">OK 播放/暫停　◀ ▶ ±10 秒　▲ ▼ ±60 秒' +
      '　數字鍵 0–9 跳去 0%–90%　CH+／CH- 播放速度' +
      '　紅色鍵字幕開關　藍色鍵片單　資訊鍵詳情' +
      (isSeries ? '　黃色鍵跳過片頭' : '') +
      (nextRec ? '　綠色鍵下一集' : '') + '　返回鍵退出</span>' +
      '</div></div></div>';
    var vid = document.getElementById('vid');
    var osd = document.getElementById('osd');
    var skipBtn = document.getElementById('skipintro');
    var nextCardEl = document.getElementById('nextcard');
    var barFill = osd.querySelector('#bar i');
    var ptime = osd.querySelector('.ptime');
    var osdTimer = null, saveTimer = null;
    var nextTimer = null, nextCount = 0;
    var nextState = { cardShown: false, counting: false,
                      cancelled: false };
    var pendingLearn = null, learnTimer = null, autoSkipped = false;
    var seekAcc = createSeekAccumulator(), seekTimer = null;
    var seekSuppressIntroLearn = false;
    var nativeLaunchedAt = 0, nativeWasHidden = false;
    var nativeStartPos = 0, nativeReportedPos = 0;
    /* AVPlay in-app control state (v1.6.5, Samsung only) */
    var nativePaused = false, nativeStopped = false;
    var nativeSavedPos = 0, lastNativeSavePos = 0;
    var plan = playbackPlan(item, global.__PLATFORM || '');
    var bufferingEl = document.getElementById('buffering');
    var bufferingTimer = null;
    var subsOn = subtitlesEnabled(localStorage.getItem(LS.subtitles));
    /* playback speed (v1.10.13): persisted preference applied to
       this title and carried to the next episode automatically */
    var playSpeed = normalizePlaybackSpeed(
      localStorage.getItem(LS.playbackSpeed));
    function applySpeed() {
      try {
        vid.defaultPlaybackRate = playSpeed;
        vid.playbackRate = playSpeed;
      } catch (e) {}
      if (inAppNative()) dispatchNativeControl('speed', 0, playSpeed);
    }
    function changeSpeed(dir) {
      var next = nextPlaybackSpeed(playSpeed, dir);
      if (next === playSpeed) {
        toast(dir > 0 ? '已經最快（' + speedLabel(playSpeed) + '）'
                      : '已經最慢（' + speedLabel(playSpeed) + '）', 2500);
      } else {
        playSpeed = next;
        try { localStorage.setItem(LS.playbackSpeed, String(playSpeed)); }
        catch (e) {}
        applySpeed();
        toast('播放速度 ' + speedLabel(playSpeed), 2500);
      }
      showOsd();
    }
    var infoShown = false;
    function paintInfo() {
      var el = document.getElementById('pinfo');
      if (!el) return;
      el.classList.toggle('hidden', !infoShown);
      if (!infoShown) return;
      el.textContent = playbackInfoLine({
        nowMs: Date.now(), position: currentPos(),
        duration: vid.duration || durationHint, speed: playSpeed,
        paused: inAppNative() ? nativePaused : vid.paused,
        width: vid.videoWidth, height: vid.videoHeight,
        subsOn: subsOn,
        hasTrack: !!(vid.textTracks && vid.textTracks.length),
        route: inAppNative() ? 'avplay' : plan.route });
    }
    function toggleInfo() {
      infoShown = !infoShown;
      paintInfo();
      showOsd(infoShown);
    }
    applySpeed();
    var durationHint = item.video && item.video.duration
      ? item.video.duration / 1000 : 0;
    /* error/stall recovery ladder (v1.6.0, pure helpers above) */
    var recovery = { freshTried: false, nativeTried: false };
    var recoveryBasePos = null, recoveryInFlight = false;
    var stallWatch = { startedAt: Date.now(), anchorTime: 0,
      lastAdvanceAt: Date.now(), graceUntil: 0, readySince: null,
      hasStarted: false };
    var stallTimer = null;
    state.player = { item: item, vid: vid, sessionId: sessionId };

    /* Samsung AVPlay plays inside this screen: keys, OSD position
       and resume saves must follow AVPlay, not the idle <video>.
       On LG the native player is a separate app (keys never reach
       us while it is foreground), so this stays Tizen-only. */
    function inAppNative() {
      return global.__PLATFORM === 'tizen' && nativeLaunched &&
        !nativeStopped;
    }
    function nativePositionNow() {
      return nativeEstimatedPosition({
        launchedAt: nativeLaunchedAt, now: Date.now(),
        startPosition: nativeStartPos,
        reportedPosition: nativeReportedPos,
        duration: vid.duration || durationHint });
    }
    function currentPos() {
      if (global.__PLATFORM !== 'tizen' || !nativeLaunched)
        return vid.currentTime || 0;
      /* stopped: launchedAt is cleared, so the wall-clock estimate
         would explode — the saved/reported position is the truth */
      if (nativeStopped)
        return nativeSavedPos || nativeReportedPos || nativeStartPos;
      return nativePositionNow();
    }
    function dispatchNativeControl(action, positionSec, speed) {
      try {
        document.dispatchEvent(new CustomEvent('odtv-native-control',
          { detail: { action: action,
              positionMs: Math.round((positionSec || 0) * 1000),
              speed: speed } }));
      } catch (e) {}
    }
    function saveNativePosition(force) {
      var pos = nativeStopped
        ? (nativeSavedPos || nativeReportedPos || nativeStartPos)
        : nativePositionNow();
      nativeSavedPos = pos;
      if (pos <= 5) return pos;
      if (force || shouldSaveNativePosition(lastNativeSavePos, pos)) {
        saveResume(itemUid(item), pos, vid.duration || durationHint);
        lastNativeSavePos = pos;
      }
      nativeSavedPos = pos;
      return pos;
    }

    function showOsd(sticky) {
      osd.style.opacity = '1';
      clearTimeout(osdTimer);
      if (!sticky) osdTimer = setTimeout(function () {
        /* AVPlay (v1.10.23): the idle <video> is always paused, so
           reading vid.paused kept the OSD up forever on Samsung */
        var pausedNow = inAppNative() ? nativePaused : vid.paused;
        if (!pausedNow) osd.style.opacity = '0';
      }, 3500);
    }
    function updateOsd() {
      /* while a seek burst is accumulating, the OSD shows the
         pending target (timeupdate would otherwise overwrite it
         with the not-yet-moved position several times a second) */
      var p = seekAcc.pending();
      if (p) {
        barFill.style.width = (p.duration
          ? Math.min(100, p.target / p.duration * 100) : 0) + '%';
        ptime.textContent = seekOsdText(p);
        return;
      }
      var d = vid.duration || durationHint || 0, t = currentPos();
      barFill.style.width = (d ? (t / d * 100) : 0) + '%';
      ptime.textContent = ((inAppNative() ? nativePaused : vid.paused)
        ? '⏸ ' : '▶ ') + fmtTime(t) +
        (d ? ' / ' + fmtTime(d) + '　剩 ' + fmtTime(Math.max(0, d - t)) : '');
      if (infoShown) paintInfo();
    }
    /* Buffering spinner: delayed 600ms so brief waits do not
       flicker; hidden as soon as frames flow or user pauses. */
    function paintBuffering(eventType) {
      var action = bufferingState(eventType,
        inAppNative() ? nativePaused : vid.paused, vid.ended);
      if (action === 'show') {
        if (!bufferingTimer) bufferingTimer = setTimeout(function () {
          bufferingTimer = null;
          if (isCurrentPlayer() && !vid.ended &&
              !(inAppNative() ? nativePaused : vid.paused))
            bufferingEl.classList.remove('hidden');
        }, 600);
      } else if (action === 'hide') {
        clearTimeout(bufferingTimer); bufferingTimer = null;
        bufferingEl.classList.add('hidden');
      }
    }
    /* Red key: subtitle on/off, preference remembered across
       episodes and restarts (default on). */
    function toggleSubtitles() {
      var hasTrack = !!(vid.textTracks && vid.textTracks.length);
      var r = subtitleToggle(subsOn, hasTrack);
      subsOn = r.on;
      try { localStorage.setItem(LS.subtitles, subsOn ? '1' : '0'); }
      catch (e) {}
      if (hasTrack)
        for (var i = 0; i < vid.textTracks.length; i++)
          vid.textTracks[i].mode = r.mode;
      if (inAppNative())
        toast('字幕偏好：' + (subsOn ? '開' : '關') +
          '（AVPlay 播放緊，外掛字幕未支援，內置字幕由電視控制）', 4000);
      else toast(subsOn
        ? (hasTrack ? '字幕：開' : '字幕：開（呢條片未有外掛字幕）')
        : '字幕：關', 3000);
      showOsd();
    }
    /* Blue key in the player (v1.10.4): same watchlist toggle as
       home/detail, without leaving playback. ctx.entry is set on
       every library route (home/detail/continue and the folder
       fallback lookup); a file the library does not know yet gets
       a plain toast instead of a silent dead key. Toggling during
       the next-episode countdown leaves the countdown running. */
    function togglePlayerWatchlist() {
      if (ctx.entry) toggleWatchlistEntry(ctx.entry);
      else toast('呢條片未入片庫，暫時加唔到片單', 3500);
      showOsd();
    }
    /* --- skip intro: button in first 90s, learn first landing --- */
    function paintSkipBtn() {
      var p = seekAcc.pending();
      var show = shouldShowSkipIntro({ isSeries: isSeries,
        currentTime: p ? p.target : currentPos(),
        duration: vid.duration || 0,
        countdown: nextState.counting });
      skipBtn.classList.toggle('hidden', !show);
      if (show) skipBtn.textContent = learnedIntro
        ? '跳過片頭（黃色鍵）'
        : '跳過片頭 +60 秒（黃色鍵，記住落點）';
    }
    function noteManualSeek(from, to) {
      var cand = introLearnCandidate({ isSeries: isSeries,
        alreadyLearned: !!learnedIntro, fromTime: from, toTime: to,
        duration: vid.duration || durationHint });
      if (!cand || !introKey) {
        if (to < from) { pendingLearn = null; clearTimeout(learnTimer); }
        return;
      }
      /* repeated fast-forwards keep updating the landing; it is
         only learned once playback settles there for a few seconds */
      pendingLearn = cand;
      clearTimeout(learnTimer);
      learnTimer = setTimeout(function () {
        if (!pendingLearn || !isCurrentPlayer()) return;
        if (Math.abs(currentPos() - pendingLearn) > 20) return;
        var store = introStore();
        store[introKey] = pendingLearn;
        saveIntroStore(store);
        learnedIntro = pendingLearn;
        pendingLearn = null;
        toast('已記住片頭長度約 ' + fmtTime(learnedIntro) +
          '，之後同劇自動跳過（設定可清除）', 5000);
        paintSkipBtn();
      }, 4000);
    }
    function skipIntro() {
      var from = currentPos();
      var plan2 = skipIntroPlan({ isSeries: isSeries,
        currentTime: from, learnedIntro: learnedIntro,
        duration: vid.duration || durationHint });
      if (plan2.action !== 'jump') {
        toast(plan2.message, 3500); showOsd(); return;
      }
      cancelPendingSeek();   /* immediate jump wins over a pending burst */
      var target = plan2.target;
      var wasEnded = vid.ended;
      if (inAppNative()) {
        dispatchNativeControl('seek', target);
        nativeReportedPos = target;
        saveNativePosition(true);
      } else vid.currentTime = target;
      /* seek loading is not a stall: re-anchor the watchdog */
      stallWatch.anchorTime = target;
      stallWatch.lastAdvanceAt = Date.now();
      stallWatch.graceUntil = Date.now() + 10000;
      if (wasEnded) vid.play().catch(function () {});
      noteManualSeek(from, target);
      toast(plan2.learned ? '已跳過片頭' : '跳過片頭中…', 2500);
      updateOsd(); showOsd(); paintSkipBtn();
    }
    skipBtn.onclick = function () { skipIntro(); };
    /* --- Netflix-style next-episode card + countdown --- */
    function paintNextCard() {
      if (!nextCardEl) return;
      nextCardEl.classList.toggle('hidden', !nextState.cardShown);
      var kicker = document.getElementById('nc-kicker');
      if (kicker) kicker.textContent = nextState.counting
        ? nextCount + ' 秒後自動播下一集' : '下一集';
      var pnext = document.getElementById('pnext');
      if (pnext && nextState.counting)
        pnext.textContent = nextCount + ' 秒後自動播下一集：' +
          nextTitle + '（OK 即播，返回鍵取消）';
      else if (pnext)
        pnext.textContent = '下一集：' + nextTitle +
          '（OK／綠色鍵即播，返回鍵取消）';
    }
    function showNextCard() {
      if (!nextRec || nextState.cancelled) return;
      nextState.cardShown = true;
      paintNextCard(); showOsd(true);
    }
    function startNextCountdown() {
      if (!nextRec) { toast('播放完畢'); exitPlayer(); return; }
      if (nextState.counting || nextState.cancelled) return;
      if (!autoNextOn()) {   /* v1.10.43: offer, never auto-play */
        showNextCard();
        toast('自動下一集已關閉（OK／綠色鍵即播下一集，返回鍵取消）',
          5000);
        return;
      }
      nextState.counting = true;
      nextState.cardShown = true;
      nextCount = 10;
      paintNextCard(); showOsd(true);
      clearInterval(nextTimer);
      nextTimer = setInterval(function () {
        if (!isCurrentPlayer()) {
          clearInterval(nextTimer); nextTimer = null; return;
        }
        nextCount--;
        if (nextCount <= 0) playNext(); else paintNextCard();
      }, 1000);
    }
    function cancelNext() {
      nextState.cancelled = true;
      nextState.counting = false;
      nextState.cardShown = false;
      clearInterval(nextTimer); nextTimer = null;
      paintNextCard();
      toast('已取消自動下一集', 3000);
      showOsd(true);
    }
    /* Pause during the countdown holds it (v1.8.0): timer stops,
       card stays up, NOT cancelled — OK/green plays next now,
       back cancels for good, and playing through the tail again
       re-arms the countdown. Playback pauses too when the
       episode has not ended yet (countdown can start in the
       last second); an ended episode just stays on its last
       frame instead of restarting from 0. */
    function holdNextCountdown() {
      if (!nextState.counting) return;
      nextState.counting = false;
      clearInterval(nextTimer); nextTimer = null;
      if (inAppNative()) {
        nativePaused = true;
        dispatchNativeControl('pause');
        saveNativePosition(true);
      } else if (!vid.ended) vid.pause();
      paintNextCard();
      toast('已暫停自動下一集（OK 即播下一集，返回鍵取消）', 4000);
      updateOsd(); showOsd(true);
    }
    /* Seeking during the countdown stops it without cancelling:
       the card stays up during the seek window (back still cancels
       for good, OK still plays next), flush hides it when the
       landing is well before the tail, and reaching the end again
       re-arms the countdown. */
    function stopNextCountdownForSeek() {
      if (!nextState.counting) return;
      nextState.counting = false;
      clearInterval(nextTimer); nextTimer = null;
      paintNextCard();
    }
    function applySeekInteraction(p) {
      var action = seekNextInteraction(nextState, p.target,
        p.duration || vid.duration || durationHint);
      if (action === 'stop-countdown') stopNextCountdownForSeek();
      else if (action === 'hide-card') {
        nextState.cardShown = false; paintNextCard();
      }
    }
    function checkNextTrigger(ended) {
      /* a pending seek burst is the user intervening: never start
         the countdown/card underneath it (flush re-checks) */
      if (seekAcc.pending()) return;
      /* currentPos/nativePaused (v1.10.23): during AVPlay the
         idle <video> sits at 0/paused, so the last-20s card and
         tail countdown could never trigger from its readings */
      var action = nextEpisodeAction(nextState, {
        hasNext: !!nextRec, ended: !!ended,
        currentTime: currentPos(),
        duration: vid.duration || durationHint,
        paused: (inAppNative() ? nativePaused : vid.paused) &&
          !ended, autoNext: autoNextOn() });
      if (action === 'start-countdown') startNextCountdown();
      else if (action === 'show-card') showNextCard();
      else if (action === 'hide-card') {
        nextState.cardShown = false; paintNextCard();
      }
    }
    /* Native fallback return: only auto-next when elapsed time
       proves the episode finished; unknown duration offers the
       card without auto-jumping. */
    function checkNativeReturn() {
      if (!nativeLaunchedAt || !isCurrentPlayer()) return;
      var estPos = nativeReturnSavePosition({
        launchedAt: nativeLaunchedAt, now: Date.now(),
        startPosition: nativeStartPos,
        reportedPosition: nativeReportedPos,
        duration: vid.duration || durationHint });
      if (estPos > 5) saveResume(itemUid(item), estPos,
        vid.duration || durationHint);
      var longAway = nativeReturnOvershoot({
        launchedAt: nativeLaunchedAt, now: Date.now(),
        startPosition: nativeStartPos,
        reportedPosition: nativeReportedPos,
        duration: vid.duration || durationHint }) >
        NATIVE_RETURN_OVERSHOOT_SEC;
      var decision = nativeReturnDecision({ hasNext: !!nextRec,
        launchedAt: nativeLaunchedAt, now: Date.now(),
        startPosition: nativeStartPos,
        reportedPosition: nativeReportedPos,
        duration: vid.duration || durationHint,
        autoNext: autoNextOn() });
      if (decision === 'start-countdown') {
        nativeLaunchedAt = 0; startNextCountdown();
      } else if (decision === 'show-card') {
        nativeLaunchedAt = 0; showNextCard();
        toast(longAway
          ? '離開咗好耐，唔肯定播完未（播完就撳 OK 睇下一集，返回鍵取消）'
          : '播完就撳 OK 睇下一集，返回鍵取消', 6000);
      } else if (decision === 'stay') {
        nativeLaunchedAt = 0;
        toast('已返回，未播完所以唔自動下一集', 4000);
        showOsd(true);
      }
    }
    function onVisibility() {
      if (document.hidden) nativeWasHidden = true;
      else if (nativeWasHidden) {
        nativeWasHidden = false;
        setTimeout(checkNativeReturn, 600);
      }
    }
    function onNativeEnded() {
      if (!isCurrentPlayer()) return;
      nativeLaunchedAt = 0;
      nativeStopped = true; nativePaused = false;
      if (vid.duration || durationHint)
        saveResume(itemUid(item), vid.duration || durationHint,
          vid.duration || durationHint);
      if (nextRec) startNextCountdown();
      else { toast('播放完畢'); exitPlayer(); }
    }
    document.addEventListener('visibilitychange', onVisibility);
    window.addEventListener('focus', checkNativeReturn);
    document.addEventListener('odtv-native-ended', onNativeEnded);
    function onNativePosition(e) {
      if (!isCurrentPlayer()) return;
      var ms = e && e.detail && e.detail.positionMs;
      if (ms > 0) {
        nativeReportedPos = ms / 1000;
        /* persist AVPlay progress as it plays (v1.6.5): back /
           stop / app-kill no longer lose the resume point */
        if (inAppNative()) {
          saveNativePosition(false);
          /* AVPlay tick (v1.10.23): HTML5 gets these from
             timeupdate, but AVPlay never fires it — the OSD
             time/bar stayed frozen at the start position, the
             skip-intro button never hid, and the next-episode
             card never appeared in the last 20s on Samsung */
          updateOsd(); paintSkipBtn(); checkNextTrigger(false);
        }
      }
    }
    document.addEventListener('odtv-native-position', onNativePosition);
    function onNativeBuffering(e) {
      if (!isCurrentPlayer() || !inAppNative()) return;
      paintBuffering(e && e.detail && e.detail.buffering
        ? 'waiting' : 'canplay');
    }
    document.addEventListener('odtv-native-buffering',
      onNativeBuffering);
    function cleanupPlayerListeners() {
      /* invalidate this session first: any async reply still in
         flight for this episode becomes a no-op (v1.7.0) */
      state.playerSession.end(sessionId);
      cancelPendingSeek();   /* never seek inside the next episode */
      document.removeEventListener('visibilitychange', onVisibility);
      window.removeEventListener('focus', checkNativeReturn);
      document.removeEventListener('odtv-native-ended', onNativeEnded);
      document.removeEventListener('odtv-native-position',
        onNativePosition);
      document.removeEventListener('odtv-native-buffering',
        onNativeBuffering);
      clearTimeout(learnTimer);
      clearTimeout(bufferingTimer); bufferingTimer = null;
      clearInterval(stallTimer); stallTimer = null;
    }
    var started = false, startToken = 0;
    /* opts.at: exact position for a recovery reload (overrides the
       stored resume point, no toast); opts.paused: reload without
       autoplaying. A token guards the metadata listener so a
       superseded start (error before metadata, then reload) can
       never seek/toast twice. */
    function start(url, opts) {
      if (started || !url || !isCurrentPlayer()) return;
      started = true;
      opts = opts || {};
      var token = ++startToken;
      /* no type attribute: webOS canPlayType rejects matroska and would
         skip the source entirely (networkState 0); let the native
         pipeline sniff the container from the stream itself */
      vid.src = url;
      vid.load();
      var resumeAt = opts.at != null ? opts.at
        : resumeDecision(findResume(resumeStore(), item), 0);
      vid.addEventListener('loadedmetadata', function once() {
        vid.removeEventListener('loadedmetadata', once);
        if (token !== startToken || !isCurrentPlayer()) return;
        var at = opts.at != null ? opts.at
          : resumeDecision(findResume(resumeStore(), item), vid.duration);
        if (at > 0) {
          vid.currentTime = at;
          if (opts.at == null)
            toast('由 ' + fmtTime(at) + ' 繼續播放（想由頭睇就按 ◀ 退到開頭）', 5000);
        } else if (resumeAt > 0) vid.currentTime = resumeAt;
        /* learned intro: auto-skip only forwards, never back from
           a resume point already past the intro; movies excluded;
           never on a recovery reload (position is exact) */
        var skipTo = opts.at != null ? 0 : introSkipTarget({
          isSeries: isSeries,
          autoSkip: autoSkipIntroEnabled(), learned: learnedIntro,
          currentTime: vid.currentTime || 0, resumeAt: at || resumeAt,
          duration: vid.duration || 0 });
        if (skipTo && !autoSkipped) {
          autoSkipped = true;
          vid.currentTime = skipTo;
          toast('已跳過片頭', 2500);
        }
        updateOsd(); paintSkipBtn();
      });
      if (opts.paused) { try { vid.pause(); } catch (e) {} }
      else vid.play().catch(function () { showOsd(true); });
      showOsd();
    }
    var lastUrl = item['@microsoft.graph.downloadUrl'] || '';
    var nativeLaunched = false;
    /* startPos: exact handover position (recovery); omitted on the
       planned MKV route, where the stored resume point is used.
       msg overrides the plan reason (empty for html5-planned
       titles that only failed at runtime). Never a filename. */
    function goNative(url, startPos, msg) {
      if (nativeLaunched || !url || !isCurrentPlayer()) return;
      nativeLaunched = true;
      nativeStopped = false; nativePaused = false;
      toast(msg || plan.reason, 6000);
      launchNative(url, 'com.webos.app.photovideo', startPos);
    }
    if (plan.route !== 'html5') {
      /* MKV/risky codec: straight to native/AVPlay, no 6s black
         screen. Fresh URL first if we have none cached. */
      ptime.textContent = plan.label + '載入中…';
      if (lastUrl) goNative(lastUrl);
    } else if (lastUrl) start(lastUrl);
    freshDownloadUrl(item).then(function (url) {
      if (url) lastUrl = url;
      if (!isCurrentPlayer()) return;
      if (plan.route !== 'html5') { goNative(lastUrl); return; }
      if (!started) start(lastUrl);
      else if (vid.readyState === 0 &&
               url && url !== vid.currentSrc) { started = false; start(url); }
    }).catch(function () {
      if (isCurrentPlayer() && plan.route !== 'html5' && lastUrl)
        goNative(lastUrl);
    });
    /* if the HTML5 pipeline will not start (webOS rejects some MKV
       streams silently, networkState stays 0), hand the URL to the
       TV's native media player app instead */
    function launchNative(url, appId, startPos) {
      var resumeAt = startPos != null ? startPos
        : resumeDecision(findResume(resumeStore(), item), durationHint);
      nativeStartPos = resumeAt || 0;
      try {
        var bridge = new PalmServiceBridge();
        bridge.onservicecallback = function (msg) {
          if (!isCurrentPlayer()) return;
          var r = {};
          try { r = JSON.parse(msg); } catch (e) {}
          if (r.returnValue === false) {
            if (global.__PLATFORM === 'tizen') {
              /* AVPlay failed: do not retry through webOS app ids
                 (the shim would just re-open AVPlay). Keep the
                 position, offer OK-to-retry / back-to-leave. */
              saveNativePosition(true);
              nativeStopped = true; nativePaused = false;
              nativeLaunchedAt = 0;
              ptime.textContent = 'AVPlay 播唔到呢條片（格式／編碼' +
                '可能電視唔支援）。撳 OK 重試，返回鍵揀過另一條。';
              showOsd(true);
            }
            else if (appId === 'com.webos.app.photovideo')
              launchNative(url, 'com.webos.app.smartshare', startPos);
            else if (appId === 'com.webos.app.smartshare')
              launchNative(url, 'com.webos.app.mediadiscovery', startPos);
            else {
              ptime.textContent = '電視播放器都開唔到呢條片，返回試另一條';
              showOsd(true);
            }
          }
        };
        bridge.call('luna://com.webos.applicationManager/launch',
          JSON.stringify({ id: appId, params: { payload: [{
            fullPath: url, artist: '', subtitle: '',
            dlnaInfo: { flagVal: 4096, cleartextSize: '-1',
              contentLength: '-1', opVal: 1,
              protocolInfo: 'http-get:*:video/x-matroska:DLNA.ORG_OP=01;' +
                'DLNA.ORG_CI=0;DLNA.ORG_FLAGS=01700000000000000000000000000000',
              duration: 0 },
            mediaType: 'VIDEO', thumbnail: '', deviceType: 'DMR',
            album: '', fileName: osdTitle,
            lastPlayPosition: Math.round(nativeStartPos * 1000),
            startPosition: nativeStartPos }] } }));
        nativeLaunchedAt = Date.now();
        ptime.textContent = (plan.route === 'avplay' ||
          global.__PLATFORM === 'tizen'
          ? '用 AVPlay 播放…' : '用電視內置播放器播放…') +
          (nativeStartPos > 5 ? '（由 ' + fmtTime(nativeStartPos) +
            ' 繼續）' : '');
        showOsd(true);
      } catch (e) {
        ptime.textContent = '載入唔到（狀態 ' + vid.networkState + '/' +
          vid.readyState + '）— 影低呢行俾 Muse';
        showOsd(true);
      }
    }
    setTimeout(function () {
      if (plan.route === 'html5' && isCurrentPlayer() &&
          vid.readyState === 0 && lastUrl) goNative(lastUrl);
    }, 6000);

    /* Error/stall recovery (v1.6.0): fresh-URL reload at the exact
       position first for network/stall failures, straight to
       native/AVPlay for decode failures, give up after native.
       See playbackRecovery for the ladder; never a filename. */
    function recoverPlayback(kind, code) {
      if (recoveryInFlight || nativeLaunched ||
          !isCurrentPlayer()) return;
      var at = vid.currentTime > 0 ? vid.currentTime
        : resumeDecision(findResume(resumeStore(), item), durationHint);
      var decision = playbackRecovery(recovery, {
        type: kind, code: code, route: plan.route,
        paused: vid.paused, ended: vid.ended });
      recovery = decision.state;
      if (decision.action === 'none') return;
      recoveryBasePos = at;
      /* a recovery reload legitimately loads for a while: grace
         period before the stall watchdog may fire again */
      stallWatch.anchorTime = at;
      stallWatch.lastAdvanceAt = Date.now();
      stallWatch.graceUntil = Date.now() + 12000;
      if (decision.action === 'fresh-url') {
        recoveryInFlight = true;
        toast('串流中斷，重新連接中…（由 ' + fmtTime(at) + ' 繼續）', 5000);
        paintBuffering('waiting');
        freshDownloadUrl(item).then(function (url) {
          recoveryInFlight = false;
          if (!url) throw new Error('no-url');
          lastUrl = url;
          if (!isCurrentPlayer() || nativeLaunched) return;
          started = false;
          start(url, { at: at, paused: false });
        }).catch(function () {
          recoveryInFlight = false;
          /* cannot even mint a fresh URL: escalate to native */
          recoverPlayback('error', 3);
        });
      } else if (decision.action === 'native') {
        saveResume(itemUid(item), at, vid.duration || durationHint);
        var msg = global.__PLATFORM === 'tizen'
          ? 'HTML5 播放失敗，改用 AVPlay 由 ' + fmtTime(at) + ' 繼續'
          : 'HTML5 播放失敗，改用電視內置播放器由 ' + fmtTime(at) + ' 繼續';
        if (lastUrl) goNative(lastUrl, at, msg);
        else {
          recoveryInFlight = true;
          freshDownloadUrl(item).then(function (url) {
            recoveryInFlight = false;
            if (!isCurrentPlayer()) return;
            lastUrl = url || lastUrl;
            goNative(lastUrl, at, msg);
          }).catch(function () {
            recoveryInFlight = false;
            toast('播唔到呢條片（格式/編碼可能電視唔支援）。返回揀過另一條。', 7000);
            showOsd(true);
          });
        }
      } else {   /* give-up */
        toast('播唔到呢條片（格式/編碼可能電視唔支援）。返回揀過另一條。', 7000);
        showOsd(true);
      }
    }
    /* Stall watchdog: sample once a second; a frozen picture /
       endless spinner recovers instead of hanging forever. */
    stallTimer = setInterval(function () {
      if (!isCurrentPlayer() || nativeLaunched ||
          recoveryInFlight || plan.route !== 'html5') return;
      var r = stallDecision(stallWatch, {
        now: Date.now(), currentTime: vid.currentTime || 0,
        paused: vid.paused, ended: vid.ended,
        readyState: vid.readyState,
        hasStarted: stallWatch.hasStarted });
      stallWatch = r.watch;
      if (r.action === 'recover') recoverPlayback('stall', 0);
    }, 1000);
    vid.addEventListener('playing', function () {
      stallWatch.hasStarted = true;
    });

    /* subtitle sidecar: same account only (merged siblings may hold a
       same-named subtitle from another drive) */
    var sameAcct = (state.siblings || []).filter(function (x) {
      return !x._accountId || !item._accountId ||
        x._accountId === item._accountId;
    });
    var side = findSidecar(item, sameAcct);
    if (!side && item.parentReference && item.parentReference.id) {
      fetchAll(childrenUrl(item.parentReference.id), 2000,
        accountForItem(item)).then(function (items) {
        tagAccountItems(items, accountForItem(item));
        var found = findSidecar(item, items);
        if (found && isCurrentPlayer()) loadSidecar(found);
      }).catch(function () {});
    }
    function loadSidecar(side) {
      var loadSub = function (url) {
        if (!url || !isCurrentPlayer()) return;
        timedFetch(url, undefined, FETCH_TIMEOUT_FILE_MS)
          .then(function (r) { return r.arrayBuffer(); })
          .then(function (buf) {
          /* Big5/GBK/UTF-16 sidecars must not go through
             Response.text() (UTF-8 only) — see v1.9.2 helper */
          var text = decodeSubtitleBytes(buf, side.name);
          if (!isCurrentPlayer()) return;
          var vtt = subtitleToVtt(side.name, text);
          var blob = new Blob([vtt], { type: 'text/vtt' });
          var track = document.createElement('track');
          track.kind = 'subtitles'; track.label = '字幕';
          track.srclang = 'zh'; track.default = true;
          track.src = URL.createObjectURL(blob);
          vid.appendChild(track);
          if (vid.textTracks[0])
            vid.textTracks[0].mode = subsOn ? 'showing' : 'hidden';
          if (subsOn) toast('已載入字幕（紅色鍵可開關）', 3500);
        }).catch(function () {});
      };
      if (side['@microsoft.graph.downloadUrl']) loadSub(side['@microsoft.graph.downloadUrl']);
      else freshDownloadUrl(side).then(loadSub).catch(function () {});
    }
    if (side) loadSidecar(side);

    vid.addEventListener('timeupdate', function () {
      if (!isCurrentPlayer()) return;
      /* 30s of progress past a recovery point re-arms the ladder,
         so a later URL expiry in the same movie recovers again */
      var rp = recoveryProgress(recovery, recoveryBasePos,
        vid.currentTime || 0);
      if (rp.reset) { recovery = rp; recoveryBasePos = null; }
      updateOsd(); paintSkipBtn(); checkNextTrigger(false);
    });
    ['waiting', 'stalled', 'seeking', 'playing', 'canplay',
     'canplaythrough'].forEach(function (ev) {
      vid.addEventListener(ev, function () { paintBuffering(ev); });
    });
    vid.addEventListener('seeked', function () {
      if (vid.readyState >= 3) paintBuffering('canplay');
      updateOsd();
    });
    vid.addEventListener('play', function () {
      updateOsd(); showOsd(); paintBuffering('waiting');
    });
    vid.addEventListener('pause', function () {
      updateOsd(); showOsd(true); paintBuffering('pause');
      saveResume(itemUid(item), vid.currentTime, vid.duration);
    });
    var playNextDone = false;
    function playNext() {
      if (!nextRec || playNextDone || !isCurrentPlayer()) return;
      playNextDone = true;
      cleanupPlayerListeners();
      clearInterval(nextTimer); nextTimer = null;
      clearInterval(saveTimer); clearTimeout(osdTimer);
      if (global.__PLATFORM === 'tizen' && nativeLaunched) {
        saveNativePosition(true);
        dispatchNativeControl('stop');   /* never play over next ep */
      } else saveResume(itemUid(item),
        vid.duration || vid.currentTime, vid.duration);
      try { vid.pause(); vid.removeAttribute('src'); vid.load(); }
      catch (e) {}
      /* keep detail focus + subtitle siblings on the next episode's
         season; playback itself uses nextRec.item's own account */
      if (state.detail === ctx.entry) {
        state.detailSeason = nextRec.season;
        state.detailTab = Math.max(0,
          ctx.entry.seasonList.indexOf(nextRec.season));
        state.detailEp = Math.max(0,
          (ctx.entry.seasons[nextRec.season] || []).indexOf(nextRec));
      }
      rememberDetailFocus(ctx.entry, nextRec, true);
      state.siblings = (ctx.entry.seasons[nextRec.season] || [])
        .map(function (r) { return r.item; }).concat(state.subtitles);
      ensureSeasonMeta(ctx.entry, nextRec.season);
      playVideo(nextRec.item, state.returnTo,
        playerCtxForEntry(ctx.entry, nextRec));
    }
    vid.addEventListener('ended', function () {
      if (!isCurrentPlayer()) return;
      paintBuffering('ended');
      if (nextRec && ctx && ctx.entry)
        rememberDetailFocus(ctx.entry, nextRec, true);
      saveResume(itemUid(item), vid.duration || 0, vid.duration);
      /* ended inside a seek burst: flush seeks back and replays
         (or, for a net-zero burst, re-runs this end handling) */
      if (seekAcc.pending()) return;
      checkNextTrigger(true);
      if (!nextRec) { toast('播放完畢'); exitPlayer(); }
    });
    vid.addEventListener('error', function () {
      if (!isCurrentPlayer()) return;
      paintBuffering('error');
      cancelPendingSeek();   /* stream is being re-fetched; drop burst */
      /* MediaError code decides the ladder: 3 decode / 4 src not
         supported goes straight to native/AVPlay, network errors
         get a fresh-URL reload at the exact position first */
      recoverPlayback('error', vid.error && vid.error.code);
    });
    saveTimer = setInterval(function () {
      if (isCurrentPlayer() && !vid.paused && vid.currentTime > 0)
        saveResume(itemUid(item), vid.currentTime, vid.duration);
    }, 10000);

    /* Coalesced seek (v1.5.7): presses accumulate a target shown
       in the OSD; one real seek fires after a 700ms pause, so a
       burst costs one OneDrive range request instead of one per
       press. Paused stays paused; seeking back from 'ended'
       (countdown) resumes playback. Intro learning and the resume
       record only ever see the final landing, never mid-burst
       values. */
    function seek(delta, opts) {
      if (opts && opts.suppressIntroLearn)
        seekSuppressIntroLearn = true;
      var p = seekAcc.press(currentPos(), delta,
        vid.duration || durationHint);
      applySeekInteraction(p);
      clearTimeout(seekTimer);
      seekTimer = setTimeout(flushPendingSeek, p.delay);
      updateOsd(); showOsd(true); paintSkipBtn();
    }
    /* Digit-key percent jump (v1.10.9): rides the same coalesced
       accumulator as +/- seeks, so 5-then-2 inside one burst lands
       on 20% with a single range request, the countdown stops and
       the card hides exactly as for a manual seek, and AVPlay gets
       the same absolute seek. A percent jump must never teach the
       intro learner (jumping to 10% is not an intro length). */
    function seekPercent(digit) {
      if (global.__PLATFORM === 'tizen' && nativeLaunched &&
          nativeStopped) {
        toast('已停播（OK 繼續播放，返回鍵退出）', 3000);
        showOsd(true); return;
      }
      var target = percentSeekTarget(digit,
        vid.duration || durationHint);
      if (target == null) {
        toast('未知道片長，暫時跳唔到百分比位置', 3000);
        showOsd(); return;
      }
      var p = seekAcc.pending();
      var base = p ? p.target : currentPos();
      seek(target - base, { suppressIntroLearn: true });
    }
    function flushPendingSeek() {
      clearTimeout(seekTimer); seekTimer = null;
      var p = seekAcc.flush();
      var suppressLearn = seekSuppressIntroLearn;
      seekSuppressIntroLearn = false;
      if (!p || !isCurrentPlayer()) return;
      applySeekInteraction(p);
      if (p.noop) {
        updateOsd(); showOsd(); paintSkipBtn();
        if (vid.ended) {   /* net-zero burst at the tail */
          if (nextRec) checkNextTrigger(true);
          else { toast('播放完畢'); exitPlayer(); }
        }
        return;
      }
      var wasEnded = vid.ended;
      if (inAppNative()) {
        dispatchNativeControl('seek', p.target);
        nativeReportedPos = p.target;
      } else vid.currentTime = p.target;
      stallWatch.anchorTime = p.target;
      stallWatch.lastAdvanceAt = Date.now();
      stallWatch.graceUntil = Date.now() + 10000;
      if (!suppressLearn) noteManualSeek(p.from, p.target);
      saveResume(itemUid(item), p.target, vid.duration || durationHint);
      if (wasEnded) vid.play().catch(function () {});
      updateOsd(); showOsd(); paintSkipBtn();
    }
    function cancelPendingSeek() {
      clearTimeout(seekTimer); seekTimer = null;
      seekSuppressIntroLearn = false;
      return seekAcc.cancel();
    }
    function exitPlayer() {
      if (!isCurrentPlayer()) return;
      cleanupPlayerListeners();
      clearInterval(saveTimer); clearTimeout(osdTimer);
      clearInterval(nextTimer); nextTimer = null;
      if (global.__PLATFORM === 'tizen' && nativeLaunched) {
        saveNativePosition(true);
        dispatchNativeControl('stop');   /* never play over home */
      } else saveResume(itemUid(item), vid.currentTime, vid.duration);
      try { vid.pause(); vid.removeAttribute('src'); vid.load(); } catch (e) {}
      state.player = null;
      if (state.returnTo === 'detail' && state.detail) renderDetail(true);
      else if (state.returnTo === 'home' && state.scanned) renderHome();
      else if (state.searchMode) { /* keep results */ renderLibrary(); }
      else loadCurrent();
    }
    /* Back/stop during AVPlay (v1.6.5): stop it, record the exact
       position, then countdown if finished else OK-to-resume
       prompt (second back exits) — same shape as returning from
       LG's native player. */
    function stopNativePlayback() {
      cancelPendingSeek();
      var pos = saveNativePosition(true);
      dispatchNativeControl('stop');
      nativeStopped = true; nativePaused = false;
      nativeLaunchedAt = 0;
      paintBuffering('pause');
      var decision = nativeStopDecision({ hasNext: !!nextRec,
        position: pos, duration: vid.duration || durationHint,
        autoNext: autoNextOn() });
      if (decision === 'start-countdown') startNextCountdown();
      else if (decision === 'show-card') {
        showNextCard();
        toast('自動下一集已關閉（OK／綠色鍵即播下一集，返回鍵取消）',
          5000);
      }
      else {
        ptime.textContent = '已停喺 ' + fmtTime(pos) +
          '（OK 繼續播放，返回鍵退出）';
        showOsd(true);
      }
    }
    function resumeNative() {
      var at = nativeSavedPos || nativeReportedPos || nativeStartPos;
      nativeLaunched = false;   /* allow goNative to relaunch */
      nativeStopped = false;
      if (lastUrl) goNative(lastUrl, at);
      else freshDownloadUrl(item).then(function (url) {
        if (!isCurrentPlayer()) return;
        lastUrl = url || lastUrl;
        if (lastUrl) goNative(lastUrl, at);
        else { nativeLaunched = true; nativeStopped = true;
          toast('重新連接唔到，返回揀過另一條', 5000); showOsd(true); }
      }).catch(function () {
        nativeLaunched = true;
        nativeStopped = true;
        toast('重新連接唔到，返回揀過另一條', 5000);
        showOsd(true);
      });
    }
    state.keyHandler = function (key) {
      if (!isCurrentPlayer()) return;
      /* AVPlay running in-app: route keys to it (v1.6.5) */
      var nk = nativeKeyAction(key, {
        nativeActive: inAppNative(),
        counting: nextState.counting, cardShown: nextState.cardShown,
        ended: !!(durationHint &&
          nativeReportedPos >= durationHint - 1),
        hasNext: !!nextRec, isSeries: isSeries });
      if (nk.action !== 'html5') {
        if (nk.action === 'stop-native') stopNativePlayback();
        else if (nk.action === 'cancel-next') {
          cancelPendingSeek(); cancelNext();
        }
        else if (nk.action === 'hold-next') holdNextCountdown();
        else if (nk.action === 'next') playNext();
        else if (nk.action === 'no-next') {
          toast(noNextEpisodeToast(isSeries), 3500); showOsd();
        }
        else if (nk.action === 'toggle-pause' ||
                 nk.action === 'play' || nk.action === 'pause') {
          nativePaused = nk.action === 'toggle-pause'
            ? !nativePaused : nk.action === 'pause';
          dispatchNativeControl(nativePaused ? 'pause' : 'play');
          if (nativePaused) saveNativePosition(true);
          updateOsd(); showOsd(nativePaused);
        }
        else if (nk.action === 'seek') seek(nk.delta);
        else if (nk.action === 'seek-percent') seekPercent(nk.digit);
        else if (nk.action === 'skip-intro') skipIntro();
        else if (nk.action === 'subtitles') toggleSubtitles();
        else if (nk.action === 'watchlist') togglePlayerWatchlist();
        else if (nk.action === 'speed') changeSpeed(nk.delta);
        else if (nk.action === 'info') toggleInfo();
        return;
      }
      /* AVPlay stopped (back pressed / ended / error): OK resumes
         it. With the next-episode card held up (v1.8.0), play
         must not fall through to the idle HTML5 <video>: if the
         reported position proves the episode ended it plays the
         next one, otherwise it resumes AVPlay where it stopped
         and hides the card (reaching the end re-arms). While the
         countdown is still running, the rules below decide. */
      if (global.__PLATFORM === 'tizen' && nativeLaunched &&
          nativeStopped && !nextState.counting &&
          (key === 'ok' || key === 'play' || key === 'playpause')) {
        var nativeEnded = !!(durationHint &&
          nativeReportedPos >= durationHint - 1);
        if (nextState.cardShown && nativeEnded && nextRec)
          playNext();
        else if (nextState.cardShown && key === 'ok' && nextRec)
          playNext();
        else {
          nextState.cardShown = false; paintNextCard();
          resumeNative();
        }
        return;
      }
      /* countdown transport rules (v1.8.0), same as AVPlay:
         pause holds the countdown, play on the held/ended card
         goes next instead of restarting the finished episode;
         back/stop cancel falls through to the branch below */
      var nca = nextCardKeyAction(key, {
        counting: nextState.counting, cardShown: nextState.cardShown,
        ended: !!vid.ended });
      if (nca === 'hold-countdown') { holdNextCountdown(); return; }
      if (nca === 'next') { playNext(); return; }
      if (key === 'back' || key === 'stop') {
        var hadPendingSeek = cancelPendingSeek();
        if (nextState.counting || nextState.cardShown) {
          cancelNext();
          if (hadPendingSeek) updateOsd();
        } else exitPlayer();
      }
      else if (key === 'red') toggleSubtitles();
      else if (key === 'blue') togglePlayerWatchlist();
      else if (key === 'yellow') skipIntro();
      else if (key === 'green') {
        if (nextRec) playNext();
        else { toast(noNextEpisodeToast(isSeries), 3500); showOsd(); }
      }
      else if (key === 'ok' &&
               (nextState.counting || nextState.cardShown)) playNext();
      else if (key === 'ok' || key === 'playpause') {
        if (vid.paused) vid.play().catch(function () {}); else vid.pause();
      }
      else if (key === 'play') vid.play().catch(function () {});
      else if (key === 'pause') vid.pause();
      else if (key === 'left' || key === 'rw') seek(-10);
      else if (key === 'right' || key === 'ff') seek(10);
      else if (key === 'up') seek(60);
      else if (key === 'down') seek(-60);
      else if (key === 'speedup') changeSpeed(1);
      else if (key === 'speeddown') changeSpeed(-1);
      else if (key === 'info') toggleInfo();
      else if (isDigitKey(key)) seekPercent(key);
    };
    vid.onclick = function () {
      if (vid.paused) vid.play().catch(function () {}); else vid.pause();
    };
  }

  /* ----- remote keys ----- */
  var KEYMAP = { 37: 'left', 38: 'up', 39: 'right', 40: 'down', 13: 'ok',
    461: 'back', 27: 'back', 8: 'back', 415: 'play', 19: 'pause',
    413: 'stop', 417: 'ff', 412: 'rw', 10252: 'playpause', 463: 'playpause',
    403: 'red', 404: 'green', 405: 'yellow', 406: 'blue',
    33: 'speedup', 34: 'speeddown',   /* webOS CH+ / CH- */
    427: 'speedup', 428: 'speeddown',   /* Tizen ChannelUp/Down */
    457: 'info' };   /* webOS + Tizen info key (v1.10.19) */
  /* digit keys (v1.10.9): player percent jump; the typing guard
     below still lets search/TMDB inputs type digits normally */
  for (var dk = 0; dk <= 9; dk++) {
    KEYMAP[48 + dk] = String(dk);
    KEYMAP[96 + dk] = String(dk);   /* numpad */
  }
  document.addEventListener('keydown', function (e) {
    var key = KEYMAP[e.keyCode];
    if (!key) return;
    var typing = document.activeElement &&
      document.activeElement.tagName === 'INPUT';
    if (typing && key !== 'back' && key !== 'ok' &&
        key !== 'up' && key !== 'down') return;   /* let keyboard type */
    /* held action keys fire once (v1.10.15); preventDefault even
       when suppressed so a held back cannot exit from home */
    if (keyRepeatSuppressed(key, e.repeat)) {
      e.preventDefault(); return; }
    if (!(key === 'back' && ((state.screen === 'library' &&
          state.stack.length <= 1 && !state.searchMode) ||
          (state.screen === 'home' && !state.homeSearch &&
           !state.catMenuOpen))))
      e.preventDefault();
    if (state.keyHandler) state.keyHandler(key);
  });

  /* ----- boot ----- */
  if (!state.clientId) showSetup();
  else if (state.accounts.length) scanAndShowHome();
  else startDeviceLogin();
})(typeof window !== 'undefined' ? window : this);
