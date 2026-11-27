const express = require("express");
const crypto = require("crypto");
const path = require("path");
const { google } = require("googleapis");

const app = express();
app.set("trust proxy", 1); // Keeps IP locking accurate on cloud hosts
app.use(express.json());
app.use(express.static(path.join(__dirname, "public")));

// ====== CONFIG ======
const PORT = process.env.PORT || 3000;
const PRESENTATION_ID = process.env.PRESENTATION_ID || "1PPToyamE7bAnRJEkWK2m2tXTHD1Fydfi9f1jzAhpR2w";
const TARGET_SLIDE_INDEX = 0;
const QR_TOKEN_VALID_MS = 15_000;
const SUBMIT_WINDOW_MS = 60_000;
const LIST_BOX_ID = "ATTENDANCE_LIST_BOX";
// ====================

// Unique ID for this class session (resets every time you restart the server)
const SESSION_ID = crypto.randomUUID();

const qrTokens = new Map();
const submitTokens = new Map();
const markedStudents = new Set(); // Layer 1: Blocks duplicate Student IDs
const markedIPs = new Set();      // Layer 3: Blocks same device IP (even Incognito)

const auth = new google.auth.GoogleAuth(
  process.env.GOOGLE_CREDENTIALS
    ? {
        credentials: JSON.parse(process.env.GOOGLE_CREDENTIALS),
        scopes: ["https://www.googleapis.com/auth/presentations"],
      }
    : {
        keyFile: path.join(__dirname, "service-account.json"),
        scopes: ["https://www.googleapis.com/auth/presentations"],
      }
);
const slides = google.slides({ version: "v1", auth });

function pruneExpired(map) {
  const now = Date.now();
  for (const [k, exp] of map.entries()) {
    if (now > exp) map.delete(k);
  }
}

// Helper: Get device IP address
function getClientIp(req) {
  const forwarded = req.headers["x-forwarded-for"];
  return (forwarded ? forwarded.split(",")[0].trim() : req.socket.remoteAddress) || "unknown";
}

// Helper: Check if the phone already has the session cookie (Layer 2)
function hasSessionCookie(req) {
  const cookies = req.headers.cookie || "";
  return cookies.split(";").some((c) => c.trim() === `attendance_done=${SESSION_ID}`);
}

async function addAttendanceToSlide(name, studentId) {
  const presentation = await slides.presentations.get({
    presentationId: PRESENTATION_ID,
  });

  const allSlides = presentation.data.slides;
  const slide =
    TARGET_SLIDE_INDEX === -1
      ? allSlides[allSlides.length - 1]
      : allSlides[TARGET_SLIDE_INDEX];

  const slideId = slide.objectId;
  const boxExists = (slide.pageElements || []).some(
    (el) => el.objectId === LIST_BOX_ID
  );

  const requests = [];

  if (!boxExists) {
    requests.push({
      createShape: {
        objectId: LIST_BOX_ID,
        shapeType: "TEXT_BOX",
        elementProperties: {
          pageObjectId: slideId,
          size: {
            width: { magnitude: 580, unit: "PT" },
            height: { magnitude: 300, unit: "PT" },
          },
          transform: {
            scaleX: 1,
            scaleY: 1,
            translateX: 60,
            translateY: 90,
            unit: "PT",
          },
        },
      },
    });
  }

  const time = new Date().toLocaleTimeString([], {
    hour: "2-digit",
    minute: "2-digit",
  });

  requests.push({
    insertText: {
      objectId: LIST_BOX_ID,
      insertionIndex: 0,
      text: `• ${name} (${studentId}) — ${time}\n`,
    },
  });

  await slides.presentations.batchUpdate({
    presentationId: PRESENTATION_ID,
    requestBody: { requests },
  });
}

// 1. Issue rotating QR token
app.get("/api/token", (req, res) => {
  pruneExpired(qrTokens);
  const token = crypto.randomUUID();
  qrTokens.set(token, Date.now() + QR_TOKEN_VALID_MS);
  res.json({ token });
});

// 2. Verify scanned QR token + block already-submitted devices immediately
app.get("/api/verify", (req, res) => {
  pruneExpired(qrTokens);

  const clientIp = getClientIp(req);
  if (hasSessionCookie(req) || markedIPs.has(clientIp)) {
    return res.status(403).json({
      valid: false,
      message: "Attendance has already been submitted from this device.",
    });
  }

  const { token } = req.query;
  const expiresAt = qrTokens.get(token);

  if (!token || !expiresAt || Date.now() > expiresAt) {
    return res.status(401).json({
      valid: false,
      message: "QR code expired. Scan the current one on screen.",
    });
  }

  const submitToken = crypto.randomUUID();
  submitTokens.set(submitToken, Date.now() + SUBMIT_WINDOW_MS);

  res.json({ valid: true, submitToken });
});

// 3. Record attendance with all 3 safety checks
app.post("/api/attendance", async (req, res) => {
  pruneExpired(submitTokens);

  const clientIp = getClientIp(req);
  if (hasSessionCookie(req) || markedIPs.has(clientIp)) {
    return res.status(403).json({
      ok: false,
      message: "Attendance has already been submitted from this device.",
    });
  }

  const { submitToken, name, studentId } = req.body;
  const expiresAt = submitTokens.get(submitToken);

  if (!submitToken || !expiresAt || Date.now() > expiresAt) {
    return res.status(401).json({
      ok: false,
      message: "Session expired. Please scan the QR code again.",
    });
  }

  const cleanName = (name || "").trim();
  const cleanId = (studentId || "").trim();
  if (!cleanName || !cleanId) {
    return res.status(400).json({ ok: false, message: "Name and ID are required." });
  }

  const normalizedId = cleanId.toLowerCase();
  if (markedStudents.has(normalizedId)) {
    return res.status(409).json({
      ok: false,
      message: "Attendance already recorded for this Student ID.",
    });
  }

  // Consume single-use token
  submitTokens.delete(submitToken);

  try {
    await addAttendanceToSlide(cleanName, cleanId);

    // Lock Student ID, IP address, and Browser Cookie
    markedStudents.add(normalizedId);
    markedIPs.add(clientIp);
    res.setHeader(
      "Set-Cookie",
      `attendance_done=${SESSION_ID}; HttpOnly; SameSite=Lax; Path=/; Max-Age=43200`
    );

    res.json({ ok: true, message: "Attendance marked on Google Slides!" });
  } catch (err) {
    console.error("Google Slides API Error:", err.message);
    res.status(500).json({ ok: false, message: "Failed to update Google Slides." });
  }
});

app.listen(PORT, () => console.log(`Server running at http://localhost:${PORT}`));
