import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import readline from "node:readline/promises";
import { stdin as input, stdout as output } from "node:process";
import pino from "pino";
import qrcode from "qrcode-terminal";
import makeWASocket, {
  DisconnectReason,
  fetchLatestBaileysVersion,
  useMultiFileAuthState,
} from "@whiskeysockets/baileys";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const DATA_DIR = process.env.IIUM_SANCTUARY_DATA || path.resolve(__dirname, "..", "..", "data");
const SOURCES_FILE = path.join(DATA_DIR, "sources.json");
const AUTH_DIR = path.join(DATA_DIR, "secrets", "wa_auth");

function norm(s) {
  return String(s || "").trim().replace(/\s+/g, " ").toLowerCase();
}

function loadSources() {
  return JSON.parse(fs.readFileSync(SOURCES_FILE, "utf8"));
}

function saveSources(data) {
  fs.writeFileSync(SOURCES_FILE, JSON.stringify(data, null, 2) + "\n", "utf8");
}

async function runSetup() {
  fs.mkdirSync(AUTH_DIR, { recursive: true });
  const { state, saveCreds } = await useMultiFileAuthState(AUTH_DIR);
  const { version } = await fetchLatestBaileysVersion();
  const logger = pino({ level: "silent" });

  let finished = false;
  const sock = makeWASocket({
    version,
    auth: state,
    logger,
    markOnlineOnConnect: false,
    printQRInTerminal: false,
    syncFullHistory: false,
  });

  sock.ev.on("creds.update", saveCreds);

  sock.ev.on("connection.update", async (update) => {
    const { connection, lastDisconnect, qr } = update;
    if (qr) {
      console.log("\n=== WhatsApp Linked Device QR (Read-Only Listener) ===");
      console.log("Scan with WhatsApp on your phone: Settings -> Linked Devices -> Link a Device\n");
      qrcode.generate(qr, { small: true });
    }

    if (connection === "open" && !finished) {
      finished = true;
      console.log("\nConnected! Fetching your group list (no messages sent or marked read)...");
      try {
        const groupsMap = await sock.groupFetchAllParticipating();
        const groups = Object.values(groupsMap).sort((a, b) =>
          String(a.subject || "").localeCompare(String(b.subject || ""))
        );
        const src = loadSources();
        const preMatchedNames = new Set((src.whatsapp_academic_groups || []).map(norm));

        console.log("\nYour WhatsApp Groups:");
        const defaultIndices = [];
        groups.forEach((g, idx) => {
          const isMatch = preMatchedNames.has(norm(g.subject));
          if (isMatch) defaultIndices.push(idx + 1);
          const tag = isMatch ? " [PRE-MATCHED]" : "";
          console.log(`  ${String(idx + 1).padStart(2, " ")}. ${g.subject}${tag}  (${g.id})`);
        });

        const rl = readline.createInterface({ input, output });
        const promptDefault = defaultIndices.join(",");
        const answer = (
          await rl.question(
            `\nEnter comma-separated numbers to whitelist [${promptDefault || "none"}]: `
          )
        ).trim();
        rl.close();

        const pickStr = answer || promptDefault;
        const selectedJids = [];
        const selectedNames = [];
        for (const part of pickStr.split(",")) {
          const i = Number.parseInt(part.trim(), 10) - 1;
          if (!Number.isNaN(i) && i >= 0 && i < groups.length) {
            selectedJids.push(groups[i].id);
            selectedNames.push(groups[i].subject);
          }
        }

        if (selectedJids.length > 0) {
          src.whatsapp_academic_jids = selectedJids;
          src.whatsapp_academic_groups = selectedNames;
          saveSources(src);
          console.log(`\nSaved ${selectedJids.length} academic group(s) to whitelist:`);
          selectedNames.forEach((n) => console.log(`  - ${n}`));
        } else {
          console.log("\nNo groups selected; whitelist left unchanged.");
        }
        console.log(`\nAuth saved locally at ${AUTH_DIR}`);
      } finally {
        sock.end();
        process.exit(0);
      }
    }

    if (connection === "close" && !finished) {
      const statusCode = lastDisconnect?.error?.output?.statusCode;
      if (statusCode === DisconnectReason.loggedOut) {
        console.error("\nWhatsApp session logged out. Delete secrets/wa_auth and re-run setup.");
        process.exit(1);
      }
      console.log("Reconnecting...");
      setTimeout(() => runSetup(), 2000);
    }
  });
}

runSetup().catch((err) => {
  console.error("Setup failed:", err);
  process.exit(1);
});
