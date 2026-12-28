// Passive, STRICTLY READ-ONLY WhatsApp academic group listener.
// Contains ZERO sendMessage, readMessages, or presence/typing code paths.
// Drops all personal DMs and non-whitelisted groups immediately in memory.

import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import pino from "pino";
import makeWASocket, {
  DisconnectReason,
  downloadMediaMessage,
  fetchLatestBaileysVersion,
  useMultiFileAuthState,
} from "@whiskeysockets/baileys";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const DATA_DIR = process.env.IIUM_SANCTUARY_DATA || path.resolve(__dirname, "..", "..", "data");
const SOURCES_FILE = path.join(DATA_DIR, "sources.json");
const AUTH_DIR = path.join(DATA_DIR, "secrets", "wa_auth");
const INBOX_FILE = path.join(DATA_DIR, "wa_inbox.jsonl");
const FILES_INBOX_DIR = path.join(DATA_DIR, "wa_files_inbox");
const ALL_GROUPS_FILE = path.join(DATA_DIR, "wa_all_groups.json");
const LOG_FILE = path.join(DATA_DIR, "wa_listener.log");
const ALLOWED_EXTS = new Set([".pdf", ".pptx", ".ppt", ".key", ".docx", ".doc", ".xlsx", ".xls", ".txt", ".csv", ".zip"]);
const MAX_FILE_BYTES = 50 * 1024 * 1024;

function log(msg) {
  const line = `[${new Date().toISOString()}] ${msg}\n`;
  try {
    fs.appendFileSync(LOG_FILE, line, "utf8");
  } catch {
    // ignore logging failure
  }
}

function norm(s) {
  return String(s || "").trim().replace(/\s+/g, " ").toLowerCase();
}

function loadWhitelist() {
  try {
    const src = JSON.parse(fs.readFileSync(SOURCES_FILE, "utf8"));
    return {
      jids: new Set((src.whatsapp_academic_jids || []).map((j) => String(j).trim()).filter(Boolean)),
      names: new Set((src.whatsapp_academic_groups || []).map(norm).filter(Boolean)),
    };
  } catch {
    return { jids: new Set(), names: new Set() };
  }
}

function extractText(message) {
  if (!message) return "";
  if (message.conversation) return message.conversation;
  if (message.extendedTextMessage?.text) return message.extendedTextMessage.text;
  if (message.imageMessage?.caption) return `[image] ${message.imageMessage.caption}`;
  if (message.videoMessage?.caption) return `[video] ${message.videoMessage.caption}`;
  if (message.documentMessage?.caption) {
    return `[document: ${message.documentMessage.fileName || "file"}] ${message.documentMessage.caption}`;
  }
  if (message.documentMessage?.fileName) {
    return `[document: ${message.documentMessage.fileName}]`;
  }
  if (message.ephemeralMessage?.message) return extractText(message.ephemeralMessage.message);
  if (message.viewOnceMessage?.message) return extractText(message.viewOnceMessage.message);
  return "";
}

async function startListener() {
  if (!fs.existsSync(AUTH_DIR)) {
    log("No wa_auth directory found. Run setup_whatsapp.mjs first.");
    process.exit(1);
  }
  fs.mkdirSync(DATA_DIR, { recursive: true });

  const { state, saveCreds } = await useMultiFileAuthState(AUTH_DIR);
  const { version } = await fetchLatestBaileysVersion();
  const logger = pino({ level: "silent" });
  const groupNamesCache = new Map();

  const sock = makeWASocket({
    version,
    auth: state,
    logger,
    markOnlineOnConnect: false,
    syncFullHistory: false,
    printQRInTerminal: false,
  });

  sock.ev.on("creds.update", saveCreds);

  sock.ev.on("connection.update", async (update) => {
    const { connection, lastDisconnect } = update;
    if (connection === "open") {
      log("Passive WhatsApp listener connected (read-only).");
      try {
        const groups = await sock.groupFetchAllParticipating();
        const groupList = [];
        for (const [jid, meta] of Object.entries(groups)) {
          const subject = meta.subject || jid;
          groupNamesCache.set(jid, subject);
          groupList.push({ jid, subject });
        }
        groupList.sort((a, b) => a.subject.localeCompare(b.subject));
        fs.writeFileSync(ALL_GROUPS_FILE, JSON.stringify(groupList, null, 2) + "\n", "utf8");
        log(`Cached ${groupNamesCache.size} group subject names.`);
      } catch (err) {
        log(`Could not refresh group metadata: ${err.message}`);
      }
    }
    if (connection === "close") {
      const code = lastDisconnect?.error?.output?.statusCode;
      if (code === DisconnectReason.loggedOut) {
        log("Logged out from WhatsApp. Re-run setup_whatsapp.mjs to relink.");
        process.exit(1);
      }
      log(`Disconnected (code=${code}); reconnecting in 10s...`);
      setTimeout(() => startListener(), 10000);
    }
  });

  sock.ev.on("messages.upsert", async ({ messages, type }) => {
    const wl = loadWhitelist();
    const selfBase = String(sock.user?.id || "").split(":")[0].split("@")[0];
    const selfLidBase = String(sock.user?.lid || "").split(":")[0].split("@")[0];
    const selfJid = selfBase ? `${selfBase}@s.whatsapp.net` : "";
    const selfLid = selfLidBase ? `${selfLidBase}@lid` : "";
    for (const msg of messages || []) {
      const chatId = msg.key?.remoteJid || "";
      const isFromMe = Boolean(msg.key?.fromMe);
      const isSelfChat = Boolean(
        (selfJid && chatId === selfJid) ||
        (selfLid && chatId === selfLid)
      );
      const hasDoc = Boolean(
        msg.message?.documentMessage ||
        msg.message?.ephemeralMessage?.message?.documentMessage ||
        msg.message?.viewOnceMessage?.message?.documentMessage ||
        msg.message?.documentWithCaptionMessage?.message?.documentMessage
      );
      if (hasDoc || isSelfChat || isFromMe) {
        log(`upsert type=${type} chat=${chatId} fromMe=${isFromMe} isSelf=${isSelfChat} hasDoc=${hasDoc}`);
      }
      // Immediately drop other personal DMs, statuses, and broadcasts in memory.
      if (!chatId.endsWith("@g.us") && !isSelfChat) continue;

      const chatName = isSelfChat ? "SELF_DROPZONE" : groupNamesCache.get(chatId) || "";
      const allowed = isSelfChat || wl.jids.has(chatId) || (chatName && wl.names.has(norm(chatName)));
      if (!allowed) continue;

      const text = extractText(msg.message);
      if (!text.trim()) continue;

      const tsSec = Number(msg.messageTimestamp || Math.floor(Date.now() / 1000));
      const tsIso = new Date(tsSec * 1000).toISOString();
      const docMsg =
        msg.message?.documentMessage ||
        msg.message?.ephemeralMessage?.message?.documentMessage ||
        msg.message?.viewOnceMessage?.message?.documentMessage ||
        msg.message?.documentWithCaptionMessage?.message?.documentMessage;

      let savedFile = "";
      let fileName = "";
      if (docMsg && docMsg.fileName) {
        fileName = String(docMsg.fileName);
        const ext = path.extname(fileName).toLowerCase();
        const fsize = Number(docMsg.fileLength || 0);
        if (ALLOWED_EXTS.has(ext) && fsize <= MAX_FILE_BYTES) {
          try {
            fs.mkdirSync(FILES_INBOX_DIR, { recursive: true });
            const buffer = await downloadMediaMessage(msg, "buffer", {}, { logger });
            const safeName = fileName.replace(/[<>:"/\\|?*\x00-\x1f]+/g, "_");
            const outPath = path.join(FILES_INBOX_DIR, `${tsSec}_${safeName}`);
            fs.writeFileSync(outPath, buffer);
            savedFile = outPath;
          } catch (err) {
            log(`Attachment download failed (${fileName}): ${err.message}`);
          }
        }
      }

      const rec = {
        source: "whatsapp",
        chat_id: chatId,
        chat_name: chatName || chatId,
        msg_id: String(msg.key?.id || `${tsSec}`),
        sender: String(msg.pushName || msg.key?.participant || ""),
        ts: tsIso,
        text: text.trim().slice(0, 4000),
        saved_file: savedFile,
        file_name: fileName,
      };
      fs.appendFileSync(INBOX_FILE, JSON.stringify(rec) + "\n", "utf8");
    }
  });
}

startListener().catch((err) => {
  log(`Fatal error: ${err.stack || err.message}`);
  process.exit(1);
});
