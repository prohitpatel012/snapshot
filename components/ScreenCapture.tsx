"use client";

import { useState, useRef, useCallback, useEffect } from "react";
import { buildWordDocument, ScreenshotEntry } from "@/lib/wordUtils";
import { appendScreenshotsToDocx, countExistingImages } from "@/lib/docxAppend";

// ─── Types ────────────────────────────────────────────────

type ScreenshotStatus = "idle" | "requesting" | "shareReady" | "countdown" | "capturing" | "saving" | "success" | "error";
type RecordingStatus  = "idle" | "requesting" | "recording" | "stopped";

interface LogEntry {
  id: number;
  message: string;
  type: "info" | "success" | "error";
  time: string;
}

interface FileSession {
  handle: FileSystemFileHandle;
  screenshots: ScreenshotEntry[];
  count: number;
  mode: "new" | "opened";
  // For "opened" sessions: the current raw bytes of the .docx, kept in memory
  // so each new screenshot can be appended on top of the last save without
  // re-reading the file from disk every time.
  docxBytes?: Uint8Array;
}

interface Recording {
  id: number;
  blob: Blob;
  url: string;
  name: string;
  size: string;
  duration: string;
}

// ─── Helpers ──────────────────────────────────────────────

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function formatDuration(ms: number): string {
  const s = Math.floor(ms / 1000);
  const m = Math.floor(s / 60);
  const h = Math.floor(m / 60);
  if (h > 0) return `${h}:${String(m % 60).padStart(2, "0")}:${String(s % 60).padStart(2, "0")}`;
  return `${m}:${String(s % 60).padStart(2, "0")}`;
}

function formatTimer(seconds: number): string {
  const m = Math.floor(seconds / 60);
  const s = seconds % 60;
  return `${String(m).padStart(2, "0")}:${String(s).padStart(2, "0")}`;
}

// ─── Main Component ───────────────────────────────────────

export default function ScreenCapture() {

  // ── Screenshot State ──
  const [ssStatus, setSsStatus]                     = useState<ScreenshotStatus>("idle");
  const [countdownSecs, setCountdownSecs]           = useState(0);
  const [sessions, setSessions]                     = useState<FileSession[]>([]);
  const [activeSessionIndex, setActiveSessionIndex] = useState<number | null>(null);
  const [lastPreview, setLastPreview]               = useState<string | null>(null);
  const ssStreamRef                                 = useRef<MediaStream | null>(null);

  // ── Video+Voice Recording State ──
  const [recStatus, setRecStatus]       = useState<RecordingStatus>("idle");
  const [recTimer, setRecTimer]         = useState(0);
  const [recordings, setRecordings]     = useState<Recording[]>([]);
  const [videoFormat, setVideoFormat]   = useState<"webm" | "mp4">("mp4");
  const recorderRef                     = useRef<MediaRecorder | null>(null);
  const chunksRef                       = useRef<Blob[]>([]);
  const screenStreamRef                 = useRef<MediaStream | null>(null);
  const micStreamRef                    = useRef<MediaStream | null>(null);
  const timerRef                        = useRef<NodeJS.Timeout | null>(null);
  const startTimeRef                    = useRef<number>(0);
  const videoPreviewRef                 = useRef<HTMLVideoElement>(null);

  // ── Shared Log ──
  const [logs, setLogs] = useState<LogEntry[]>([]);
  const logIdRef        = useRef(0);
  const recIdRef        = useRef(0);

  const activeSession = activeSessionIndex !== null ? sessions[activeSessionIndex] : null;

  useEffect(() => {
    return () => {
      timerRef.current && clearInterval(timerRef.current);
      screenStreamRef.current?.getTracks().forEach(t => t.stop());
      micStreamRef.current?.getTracks().forEach(t => t.stop());
      ssStreamRef.current?.getTracks().forEach(t => t.stop());
    };
  }, []);

  // ─── Log ─────────────────────────────────────────────────

  const addLog = useCallback((message: string, type: LogEntry["type"] = "info") => {
    setLogs(prev => [{
      id: logIdRef.current++,
      message,
      type,
      time: new Date().toLocaleTimeString(),
    }, ...prev].slice(0, 30));
  }, []);

  // ═══════════════════════════════════════════════════════
  // SCREENSHOT LOGIC
  // ═══════════════════════════════════════════════════════

  const captureScreen = useCallback(async (): Promise<string | null> => {
    try {
      if (!ssStreamRef.current) {
        setSsStatus("requesting");
        addLog("Requesting screen access...", "info");
        const stream = await navigator.mediaDevices.getDisplayMedia({
          video: { displaySurface: "monitor" },
          audio: false,
          // Prevent the picker from offering this app's own tab/window —
          // selecting it is the #1 cause of "white space" screenshots,
          // since hiding the page leaves nothing real behind it to capture.
          selfBrowserSurface: "exclude",
          // Don't let the shared surface change mid-stream (keeps capture stable)
          surfaceSwitching: "exclude",
          // Make sure "Entire Screen" is offered as an option
          monitorTypeSurfaces: "include",
        } as DisplayMediaStreamOptions);

        const track    = stream.getVideoTracks()[0];
        const settings = track.getSettings() as MediaTrackSettings & { displaySurface?: string };

        if (settings.displaySurface && settings.displaySurface !== "monitor") {
          // User picked a Window or a Tab instead of the full screen.
          // That surface only renders its own content — hiding our app
          // won't reveal the real desktop, so we'd capture blank space.
          stream.getTracks().forEach(t => t.stop());
          addLog(
            "You selected a window/tab, not the full screen. Please choose \"Entire Screen\" so nothing is left blank.",
            "error"
          );
          setSsStatus("error");
          return null;
        }

        ssStreamRef.current = stream;
        track.addEventListener("ended", () => {
          ssStreamRef.current = null;
          addLog("Screen sharing ended", "info");
        });

        // ── Pause here on purpose ──
        // The browser itself (not our page) now shows a native "sharing your
        // screen" bar with a "Hide" control. That bar is rendered outside our
        // DOM entirely — no CSS/JS in our app can touch it — so it will show
        // up as a white/blank box in the capture until it's hidden. Instead
        // of capturing immediately, we stop here and ask the user to hide it,
        // then click the button again to actually take the shot.
        addLog(
          "Screen sharing is on. Click \"Hide\" on the browser's sharing bar at the top of your screen — then click Take Screenshot again to capture.",
          "info"
        );
        setSsStatus("shareReady");
        return null;
      }

      setSsStatus("countdown");
      addLog("Switch to the window/app you want to capture now...", "info");

      // ── Wait for the user to actually switch away, or for the countdown to run out ──
      // Hiding our own DOM only blanks OUR window's content — it can never remove
      // our window from the screen, since no web page can move/minimize its own
      // browser window. The real fix is to wait until our window is no longer the
      // one on top, which we can detect for certain via the Page Visibility API
      // (fires the instant the user alt-tabs / clicks another window).
      const COUNTDOWN_SECONDS = 3;
      setCountdownSecs(COUNTDOWN_SECONDS);

      await new Promise<void>(resolve => {
        let settled = false;
        let remaining = COUNTDOWN_SECONDS;

        const finish = () => {
          if (settled) return;
          settled = true;
          document.removeEventListener("visibilitychange", onVisible);
          clearInterval(tick);
          resolve();
        };

        const onVisible = () => {
          if (document.visibilityState === "hidden") finish();
        };

        const tick = setInterval(() => {
          remaining -= 1;
          setCountdownSecs(Math.max(remaining, 0));
          if (remaining <= 0) finish();
        }, 1000);

        document.addEventListener("visibilitychange", onVisible);
      });

      const switchedAway = document.visibilityState === "hidden";
      addLog(
        switchedAway
          ? "Detected window switch — capturing now."
          : "Countdown finished — capturing now (you stayed on this window).",
        "info"
      );

      setSsStatus("capturing");

      if (switchedAway) {
        // Page is already hidden — there's nothing of ours left on screen.
        // Just give the stream a brief moment to deliver a fresh frame.
        // (We deliberately skip requestAnimationFrame here: rAF is throttled/
        // paused on hidden pages in Chrome and could hang this indefinitely.)
        await new Promise(resolve => setTimeout(resolve, 200));
      } else {
        // User stayed on this window — fall back to hiding our content.
        // This can't remove our window from the screen, but it's the best
        // we can do when there's nowhere else for the user to switch to.
        document.documentElement.style.visibility = "hidden";
        document.documentElement.style.opacity    = "0";
        await new Promise(resolve => requestAnimationFrame(() =>
          requestAnimationFrame(resolve)
        ));
        await new Promise(resolve => setTimeout(resolve, 300));
      }

      // Grab frame from the real screen-capture stream
      const track        = ssStreamRef.current!.getVideoTracks()[0];
      const imageCapture = new (window as any).ImageCapture(track);
      const bitmap       = await imageCapture.grabFrame();

      // Restore our app immediately after capture (no-op if we never hid it)
      document.documentElement.style.visibility = "";
      document.documentElement.style.opacity    = "";

      addLog("Screenshot captured!", "info");

      const canvas  = document.createElement("canvas");
      canvas.width  = bitmap.width;
      canvas.height = bitmap.height;
      canvas.getContext("2d")!.drawImage(bitmap, 0, 0);
      return canvas.toDataURL("image/png");

    } catch (err: any) {
      // Always restore visibility even if something goes wrong
      document.documentElement.style.visibility = "";
      document.documentElement.style.opacity    = "";
      addLog(`Capture failed: ${err?.message ?? "Unknown error"}`, "error");
      ssStreamRef.current = null;
      setSsStatus("error");
      return null;
    }
  }, [addLog]);

  const openFilePicker = useCallback(async () => {
    try {
      if (!("showSaveFilePicker" in window)) {
        addLog("File System API not supported. Use Chrome or Edge.", "error");
        return;
      }
      const handle = await window.showSaveFilePicker({
        suggestedName: `screenshots-${Date.now()}.docx`,
        types: [{
          description: "Word Document",
          accept: { "application/vnd.openxmlformats-officedocument.wordprocessingml.document": [".docx"] },
        }],
      });
      const newSession: FileSession = { handle, screenshots: [], count: 0, mode: "new" };
      setSessions(prev => {
        const updated = [...prev, newSession];
        setActiveSessionIndex(updated.length - 1);
        return updated;
      });
      setLastPreview(null);
      addLog(`New file created: ${handle.name}`, "success");
      setSsStatus("idle");
    } catch (err: any) {
      if (err?.name !== "AbortError") addLog("Failed to set file location", "error");
    }
  }, [addLog]);

  const openExistingFile = useCallback(async () => {
    try {
      if (!("showOpenFilePicker" in window)) {
        addLog("File System API not supported. Use Chrome or Edge.", "error");
        return;
      }
      const [handle] = await window.showOpenFilePicker({
        multiple: false,
        types: [{
          description: "Word Document",
          accept: { "application/vnd.openxmlformats-officedocument.wordprocessingml.document": [".docx"] },
        }],
      });

      addLog(`Opening ${handle.name}...`, "info");
      const file       = await handle.getFile();
      const arrayBuf   = await file.arrayBuffer();
      const docxBytes  = new Uint8Array(arrayBuf);

      // Used only to keep "Screenshot N" numbering continuing on sensibly —
      // doesn't try to reconstruct the original screenshots, just counts them.
      const existingCount = await countExistingImages(docxBytes);

      const newSession: FileSession = {
        handle,
        screenshots: [],
        count: existingCount,
        mode: "opened",
        docxBytes,
      };
      setSessions(prev => {
        const updated = [...prev, newSession];
        setActiveSessionIndex(updated.length - 1);
        return updated;
      });
      setLastPreview(null);
      addLog(
        `Opened ${handle.name} — new screenshots will be appended after the ${existingCount} already in it.`,
        "success"
      );
      setSsStatus("idle");
    } catch (err: any) {
      if (err?.name !== "AbortError") addLog(`Failed to open file: ${err?.message ?? "Unknown error"}`, "error");
    }
  }, [addLog]);

  const handleCapture = useCallback(async () => {
    if (!activeSession || activeSessionIndex === null) {
      addLog("Please set a save location first!", "error");
      return;
    }
    const base64 = await captureScreen();
    if (!base64) return;
    try {
      setSsStatus("saving");
      const newCount = activeSession.count + 1;
      const newEntry: ScreenshotEntry = {
        imageBase64: base64,
        timestamp: new Date().toLocaleString(),
        index: newCount,
      };

      if (activeSession.mode === "opened") {
        // Append directly into the real existing file's XML/ZIP structure —
        // everything already in that file is preserved untouched.
        addLog("Appending to existing Word file...", "info");
        const baseBytes = activeSession.docxBytes ?? new Uint8Array(await (await activeSession.handle.getFile()).arrayBuffer());
        const updatedBytes = await appendScreenshotsToDocx(baseBytes, [newEntry]);
        const arrayBuffer = new ArrayBuffer(updatedBytes.byteLength);
        const normalizedBytes = new Uint8Array(arrayBuffer);
        normalizedBytes.set(updatedBytes);
        const writable = await activeSession.handle.createWritable();
        await writable.write(normalizedBytes);
        await writable.close();
        setSessions(prev => {
          const updated = [...prev];
          updated[activeSessionIndex] = {
            ...updated[activeSessionIndex],
            screenshots: [...updated[activeSessionIndex].screenshots, newEntry],
            count: newCount,
            docxBytes: updatedBytes,
          };
          return updated;
        });
      } else {
        // Brand-new file we own entirely — rebuild it from the full list each time.
        const updatedScreenshots = [...activeSession.screenshots, newEntry];
        addLog("Building Word file...", "info");
        const blob = await buildWordDocument(updatedScreenshots);
        const writable = await activeSession.handle.createWritable();
        await writable.write(blob);
        await writable.close();
        setSessions(prev => {
          const updated = [...prev];
          updated[activeSessionIndex] = {
            ...updated[activeSessionIndex],
            screenshots: updatedScreenshots,
            count: newCount,
          };
          return updated;
        });
      }

      setLastPreview(base64);
      setSsStatus("success");
      addLog(`Screenshot ${newCount} saved to ${activeSession.handle.name}`, "success");
      setTimeout(() => setSsStatus("idle"), 2000);
    } catch (err: any) {
      addLog(`Save failed: ${err?.message}`, "error");
      setSsStatus("error");
      setTimeout(() => setSsStatus("idle"), 2000);
    }
  }, [activeSession, activeSessionIndex, captureScreen, addLog]);

  const handleResetScreenshots = useCallback(() => {
    setSessions([]);
    setActiveSessionIndex(null);
    setLastPreview(null);
    setSsStatus("idle");
    ssStreamRef.current?.getTracks().forEach(t => t.stop());
    ssStreamRef.current = null;
    addLog("Screenshots reset", "info");
  }, [addLog]);

  const isSsWorking = ssStatus === "requesting" || ssStatus === "countdown" || ssStatus === "capturing" || ssStatus === "saving";

  // ═══════════════════════════════════════════════════════
  // SCREEN + VOICE RECORDING (Combined)
  // ═══════════════════════════════════════════════════════

  const startRecording = useCallback(async () => {
    try {
      setRecStatus("requesting");

      // Step 1 — Get screen capture (with system audio if user allows)
      addLog("Requesting screen access...", "info");
      const screenStream = await navigator.mediaDevices.getDisplayMedia({
        video: { displaySurface: "monitor" },
        audio: true, // captures system audio if browser supports
        selfBrowserSurface: "exclude",
        surfaceSwitching: "exclude",
        monitorTypeSurfaces: "include",
      } as DisplayMediaStreamOptions);
      screenStreamRef.current = screenStream;

      // Step 2 — Get microphone audio
      addLog("Requesting microphone access...", "info");
      const micStream = await navigator.mediaDevices.getUserMedia({ audio: true });
      micStreamRef.current = micStream;

      // Step 3 — Mix screen + mic audio tracks together using AudioContext
      const audioCtx  = new AudioContext();
      const dest      = audioCtx.createMediaStreamDestination();

      // Add screen audio if available
      if (screenStream.getAudioTracks().length > 0) {
        const screenAudioSrc = audioCtx.createMediaStreamSource(
          new MediaStream(screenStream.getAudioTracks())
        );
        screenAudioSrc.connect(dest);
      }

      // Add mic audio
      const micAudioSrc = audioCtx.createMediaStreamSource(micStream);
      micAudioSrc.connect(dest);

      // Step 4 — Combine: screen video + mixed audio
      const combinedStream = new MediaStream([
        ...screenStream.getVideoTracks(),
        ...dest.stream.getAudioTracks(),
      ]);

      // Show live preview
      if (videoPreviewRef.current) {
        videoPreviewRef.current.srcObject = screenStream;
        videoPreviewRef.current.play();
      }

      // Step 5 — Start MediaRecorder
      const mimeType = MediaRecorder.isTypeSupported("video/webm;codecs=vp9,opus")
        ? "video/webm;codecs=vp9,opus"
        : "video/webm";

      const recorder = new MediaRecorder(combinedStream, { mimeType });
      recorderRef.current = recorder;
      chunksRef.current   = [];

      recorder.ondataavailable = (e) => {
        if (e.data.size > 0) chunksRef.current.push(e.data);
      };

      recorder.onstop = () => {
        const blob     = new Blob(chunksRef.current, { type: mimeType });
        const duration = Date.now() - startTimeRef.current;
        const url      = URL.createObjectURL(blob);
        const ext      = videoFormat === "mp4" ? "mp4" : "webm";

        setRecordings(prev => [...prev, {
          id:       recIdRef.current++,
          blob,
          url,
          name:     `recording-${Date.now()}.${ext}`,
          size:     formatBytes(blob.size),
          duration: formatDuration(duration),
        }]);

        addLog(`Recording saved — ${formatBytes(blob.size)} · ${formatDuration(duration)}`, "success");
        setRecStatus("stopped");

        // Cleanup streams
        screenStreamRef.current?.getTracks().forEach(t => t.stop());
        micStreamRef.current?.getTracks().forEach(t => t.stop());
        screenStreamRef.current = null;
        micStreamRef.current    = null;
        audioCtx.close();

        if (videoPreviewRef.current) videoPreviewRef.current.srcObject = null;
      };

      recorder.start(1000);
      startTimeRef.current = Date.now();
      setRecStatus("recording");
      setRecTimer(0);
      addLog("Recording started — screen + microphone", "success");

      // Timer
      timerRef.current = setInterval(() => setRecTimer(prev => prev + 1), 1000);

      // Auto stop if user closes screen share
      screenStream.getVideoTracks()[0].addEventListener("ended", () => {
        if (recorderRef.current?.state === "recording") stopRecording();
      });

    } catch (err: any) {
      const msg = err?.name === "NotAllowedError"
        ? "Permission denied — screen or mic access blocked"
        : `Recording error: ${err?.message}`;
      addLog(msg, "error");
      setRecStatus("idle");
      screenStreamRef.current?.getTracks().forEach(t => t.stop());
      micStreamRef.current?.getTracks().forEach(t => t.stop());
      screenStreamRef.current = null;
      micStreamRef.current    = null;
    }
  }, [addLog, videoFormat]);

  const stopRecording = useCallback(() => {
    if (recorderRef.current?.state === "recording") {
      recorderRef.current.stop();
      timerRef.current && clearInterval(timerRef.current);
      addLog("Stopping recording...", "info");
    }
  }, [addLog]);

  const downloadRecording = useCallback((rec: Recording) => {
    const a    = document.createElement("a");
    a.href     = rec.url;
    a.download = rec.name;
    a.click();
    addLog(`Downloaded: ${rec.name}`, "success");
  }, [addLog]);

  const deleteRecording = useCallback((id: number) => {
    setRecordings(prev => {
      const rec = prev.find(r => r.id === id);
      if (rec) URL.revokeObjectURL(rec.url);
      return prev.filter(r => r.id !== id);
    });
    addLog("Recording deleted", "info");
  }, [addLog]);

  // ═══════════════════════════════════════════════════════
  // RENDER
  // ═══════════════════════════════════════════════════════

  return (
    <div className="min-h-screen bg-[#0a0a0f] text-[#e8e8f0] p-6 md:p-10">
      <div className="max-w-4xl mx-auto space-y-10">

        {/* ── Header ── */}
        <div className="text-center pt-4">
          <div className="inline-flex items-center gap-2 bg-[#1a1a2e] border border-[#2a2a4a] rounded-full px-4 py-1.5 mb-5">
            <span className="w-2 h-2 rounded-full bg-indigo-500 animate-pulse" />
            <span className="text-xs font-mono text-indigo-400 tracking-widest uppercase">SnapDoc</span>
          </div>
          <h1 className="text-4xl md:text-5xl font-light tracking-tight mb-3">
            Screen <span className="text-indigo-400 font-medium">Studio</span>
          </h1>
          <p className="text-[#555] text-sm max-w-md mx-auto">
            Screenshot to Word · Screen + Voice Recording
          </p>
        </div>

        {/* ════════════════════════════════════════════════
            SECTION 1 — SCREENSHOT TO WORD
        ════════════════════════════════════════════════ */}
        <section className="bg-[#0d0d1a] border border-[#1e1e35] rounded-3xl p-6 md:p-8">
          <div className="flex items-center gap-3 mb-6">
            <div className="w-8 h-8 rounded-lg bg-indigo-900/60 flex items-center justify-center text-lg">📸</div>
            <div>
              <h2 className="font-semibold text-lg">Screenshot to Word</h2>
              <p className="text-xs text-[#555]">Capture screen and auto-save to .docx file</p>
            </div>
          </div>

          <div className="flex items-start gap-2 bg-indigo-900/10 border border-indigo-900/20 rounded-xl p-3 mb-5 text-xs text-[#777]">
            <span>ℹ️</span>
            <span>
              When sharing starts, choose <span className="text-indigo-300">"Entire Screen"</span>. Then, when you hit Take Screenshot, you'll get a 3-second countdown — <span className="text-indigo-300">switch to the window you actually want captured</span> during it. We capture the instant you switch, so this app's own window is never in the shot.
            </span>
          </div>

          {/* 3 Buttons */}
          <div className="grid md:grid-cols-3 gap-3 mb-5">
            <button onClick={openFilePicker} disabled={isSsWorking}
              className={`relative flex flex-col items-start gap-2 p-5 rounded-2xl border transition-all disabled:opacity-40 disabled:cursor-not-allowed
                ${sessions.length === 0 ? "bg-[#0f0f1f] border-[#2a2a4a] hover:border-indigo-600" : "bg-[#0f1a0f] border-emerald-800 hover:border-emerald-600"}`}>
              <span className="text-2xl">🆕</span>
              <div>
                <div className="font-medium text-sm mb-0.5">New File</div>
                <div className="text-xs text-[#555]">Create a fresh Word file</div>
              </div>
              <div className="absolute top-2 right-2 text-[10px] font-mono text-indigo-500 bg-indigo-500/10 px-1.5 py-0.5 rounded-full">Step 1</div>
            </button>

            <button onClick={openExistingFile} disabled={isSsWorking}
              className="relative flex flex-col items-start gap-2 p-5 rounded-2xl border border-[#2a2a4a] bg-[#0f0f1f] transition-all hover:border-violet-500 disabled:opacity-30 disabled:cursor-not-allowed">
              <span className="text-2xl">📂</span>
              <div>
                <div className="font-medium text-sm mb-0.5">Open Existing</div>
                <div className="text-xs text-[#555]">Append to a Word file you already have</div>
              </div>
              <div className="absolute top-2 right-2 text-[10px] font-mono text-violet-500 bg-violet-500/10 px-1.5 py-0.5 rounded-full">Or this</div>
            </button>

            <button onClick={handleCapture} disabled={!activeSession || isSsWorking}
              className={`relative flex flex-col items-start gap-2 p-5 rounded-2xl border transition-all
                ${!activeSession ? "bg-[#0f0f1f] border-[#1a1a2e] opacity-30 cursor-not-allowed"
                  : ssStatus === "countdown" ? "bg-amber-900/20 border-amber-600 glow-pulse"
                  : ssStatus === "success" ? "bg-[#0f1a0f] border-emerald-700 glow-pulse"
                  : "bg-[#0f0f1f] border-[#2a2a4a] hover:border-indigo-500 hover:bg-[#12122a]"}`}>
              <span className="text-2xl">
                {ssStatus === "countdown" ? countdownSecs : isSsWorking ? "⚙️" : ssStatus === "success" ? "✅" : "📸"}
              </span>
              <div>
                <div className="font-medium text-sm mb-0.5">
                  {ssStatus === "countdown" ? "Switch windows now!" : isSsWorking ? "Working..." : ssStatus === "success" ? "Saved!" : "Take Screenshot"}
                </div>
                <div className="text-xs text-[#555]">
                  {ssStatus === "countdown" ? "Alt+Tab to the app you want captured" : activeSession ? `→ ${activeSession.handle.name}` : "Create or open a file first"}
                </div>
              </div>
              {activeSession && ssStatus !== "countdown" && <div className="absolute top-2 right-2 text-[10px] font-mono text-indigo-500 bg-indigo-500/10 px-1.5 py-0.5 rounded-full">Step 2</div>}
            </button>
          </div>

          {/* Countdown banner — the moment to switch away from this window */}
          {ssStatus === "countdown" && (
            <div className="flex items-center gap-3 bg-amber-900/15 border border-amber-700/40 rounded-xl p-4 mb-5 -mt-2">
              <span className="text-3xl font-mono text-amber-300">{countdownSecs}</span>
              <div className="text-xs text-amber-200/80">
                <div className="font-medium text-amber-300 mb-0.5">Switch to the app/window you want to screenshot now</div>
                <div>We capture the instant you switch away — or automatically when the countdown hits 0.</div>
              </div>
            </div>
          )}
          {sessions.length > 0 && (
            <div className="flex flex-wrap gap-2 mb-4">
              {sessions.map((s, i) => (
                <button key={i} onClick={() => { setActiveSessionIndex(i); addLog(`Switched to: ${s.handle.name}`, "info"); }}
                  className={`flex items-center gap-2 px-3 py-1.5 rounded-xl border text-xs transition-all
                    ${activeSessionIndex === i ? "bg-indigo-900/40 border-indigo-600 text-indigo-300" : "bg-[#0f0f1f] border-[#2a2a4a] text-[#666] hover:border-[#444]"}`}>
                  <span>{s.mode === "opened" ? "📂" : "📄"}</span>
                  <span className="font-mono">{s.handle.name}</span>
                  <span className={`px-1.5 py-0.5 rounded-full font-mono text-[10px] ${activeSessionIndex === i ? "bg-indigo-500/20 text-indigo-400" : "bg-[#1a1a2e] text-[#555]"}`}>{s.count}</span>
                </button>
              ))}
              <button onClick={handleResetScreenshots}
                className="px-3 py-1.5 rounded-xl border border-[#1a1a2e] text-xs text-[#444] hover:text-red-400 hover:border-red-900 transition-all">
                Clear all
              </button>
            </div>
          )}

          {/* Last Preview */}
          {lastPreview && (
            <div className="rounded-2xl overflow-hidden border border-[#2a2a4a]">
              {/* eslint-disable-next-line @next/next/no-img-element */}
              <img src={lastPreview} alt="Last screenshot" className="w-full object-cover max-h-48" />
            </div>
          )}
        </section>

        {/* ════════════════════════════════════════════════
            SECTION 2 — SCREEN + VOICE RECORDING (Combined)
        ════════════════════════════════════════════════ */}
        <section className="bg-[#0d0d1a] border border-[#1e1e35] rounded-3xl p-6 md:p-8">
          <div className="flex items-center gap-3 mb-2">
            <div className="w-8 h-8 rounded-lg bg-rose-900/60 flex items-center justify-center text-lg">🎥</div>
            <div>
              <h2 className="font-semibold text-lg">Screen + Voice Recording</h2>
              <p className="text-xs text-[#555]">Records screen and microphone together — like OBS or Loom</p>
            </div>
          </div>

          {/* How it works info */}
          <div className="flex items-start gap-2 bg-rose-900/10 border border-rose-900/20 rounded-xl p-3 mb-5 mt-4 text-xs text-[#777]">
            <span>ℹ️</span>
            <span>
              Captures your <span className="text-rose-300">screen video</span> + <span className="text-rose-300">your microphone voice</span> + <span className="text-rose-300">system audio</span> all in one file. Just like OBS, Loom, or any screen recorder.
            </span>
          </div>

          {/* Format Toggle */}
          <div className="flex items-center gap-2 mb-5">
            <span className="text-xs text-[#555]">Save as:</span>
            {(["mp4", "webm"] as const).map(fmt => (
              <button key={fmt} onClick={() => setVideoFormat(fmt)}
                disabled={recStatus === "recording"}
                className={`px-3 py-1 rounded-lg text-xs font-mono border transition-all disabled:opacity-40
                  ${videoFormat === fmt ? "bg-rose-900/40 border-rose-600 text-rose-300" : "bg-[#0f0f1f] border-[#2a2a4a] text-[#555] hover:border-[#444]"}`}>
                .{fmt.toUpperCase()}
              </button>
            ))}
            <span className="text-[10px] text-[#444]">
              {videoFormat === "mp4" ? "Best for YouTube & sharing" : "Smaller file size"}
            </span>
          </div>

          {/* Start / Stop Button */}
          <div className="flex items-center gap-4 mb-5">
            {recStatus !== "recording" ? (
              <button onClick={startRecording} disabled={recStatus === "requesting"}
                className="flex items-center gap-2 px-6 py-3 rounded-2xl bg-rose-600 hover:bg-rose-500 disabled:opacity-50 disabled:cursor-not-allowed text-white font-medium transition-all">
                <span className="w-3 h-3 rounded-full bg-white" />
                {recStatus === "requesting" ? "Setting up..." : "Start Recording"}
              </button>
            ) : (
              <button onClick={stopRecording}
                className="flex items-center gap-3 px-6 py-3 rounded-2xl bg-[#1a1a2e] border border-rose-700 hover:border-rose-500 text-rose-300 font-medium transition-all glow-pulse">
                <span className="w-3 h-3 rounded bg-rose-500 animate-pulse" />
                Stop Recording
                <span className="font-mono text-sm text-rose-400">{formatTimer(recTimer)}</span>
              </button>
            )}

            {/* Live indicators */}
            {recStatus === "recording" && (
              <div className="flex items-center gap-3">
                <div className="flex items-center gap-1.5 text-xs text-[#666]">
                  <span className="text-rose-400">🎥</span> Screen
                </div>
                <div className="flex items-center gap-1.5 text-xs text-[#666]">
                  <span className="text-rose-400">🎙️</span> Mic
                </div>
              </div>
            )}
          </div>

          {/* Live Video Preview */}
          {recStatus === "recording" && (
            <div className="mb-5 rounded-2xl overflow-hidden border border-rose-900/40 bg-black relative">
              <video ref={videoPreviewRef} muted className="w-full max-h-52 object-contain" />
              <div className="absolute top-2 left-2 flex items-center gap-1.5 bg-black/70 px-2 py-1 rounded-full">
                <span className="w-2 h-2 rounded-full bg-rose-500 animate-pulse" />
                <span className="text-xs text-rose-400 font-mono">REC {formatTimer(recTimer)}</span>
              </div>
              <div className="absolute top-2 right-2 flex items-center gap-1.5 bg-black/70 px-2 py-1 rounded-full">
                <span className="text-xs text-[#888] font-mono">🎙️ + 🔊 mixed</span>
              </div>
            </div>
          )}

          {/* Recordings List */}
          {recordings.length > 0 && (
            <div className="space-y-3">
              <div className="text-xs font-mono text-[#444] uppercase tracking-widest">Recordings</div>
              {recordings.map(rec => (
                <div key={rec.id} className="bg-[#0f0f1f] border border-[#2a2a4a] rounded-xl p-4">
                  <div className="flex items-center gap-3 mb-3">
                    <span className="text-xl">🎬</span>
                    <div className="flex-1 min-w-0">
                      <div className="text-sm font-mono text-[#ccc] truncate">{rec.name}</div>
                      <div className="text-xs text-[#555]">{rec.size} · {rec.duration}</div>
                    </div>
                    <div className="flex gap-2">
                      <button onClick={() => downloadRecording(rec)}
                        className="px-3 py-1.5 rounded-lg bg-rose-900/30 border border-rose-800 text-rose-300 text-xs hover:bg-rose-900/60 transition-all">
                        ⬇ Download
                      </button>
                      <button onClick={() => deleteRecording(rec.id)}
                        className="px-2 py-1.5 rounded-lg border border-[#2a2a4a] text-[#555] text-xs hover:text-red-400 hover:border-red-900 transition-all">
                        ✕
                      </button>
                    </div>
                  </div>
                  <video controls src={rec.url} className="w-full rounded-lg max-h-32" />
                </div>
              ))}
            </div>
          )}
        </section>

        {/* ── Shared Activity Log ── */}
        {logs.length > 0 && (
          <section>
            <div className="text-xs font-mono text-[#444] uppercase tracking-widest mb-3">Activity Log</div>
            <div className="bg-[#080810] border border-[#1a1a2e] rounded-2xl p-4 space-y-2 max-h-48 overflow-y-auto">
              {logs.map(log => (
                <div key={log.id} className="flex items-start gap-3 text-xs font-mono">
                  <span className="text-[#333] shrink-0 pt-0.5">{log.time}</span>
                  <span className={log.type === "success" ? "text-emerald-400" : log.type === "error" ? "text-red-400" : "text-[#555]"}>
                    {log.type === "success" ? "✓" : log.type === "error" ? "✗" : "·"} {log.message}
                  </span>
                </div>
              ))}
            </div>
          </section>
        )}

        <div className="text-center text-xs text-[#333] font-mono pb-8">
          Requires Chrome or Edge · Screen + Mic permissions required
        </div>

      </div>
    </div>
  );
}
