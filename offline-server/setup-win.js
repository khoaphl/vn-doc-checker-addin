#!/usr/bin/env node
/**
 * Trình khởi tạo & làm mới môi trường Offline PC Đồng Tháp (Thuần Node.js - không cần PowerShell/Admin)
 * 1. Tự sinh chứng chỉ SSL X.509 v3 cho localhost (DNS:localhost, IP:127.0.0.1) tại offline-server/certs/
 * 2. Tự nạp chứng chỉ vào CurrentUser\Root qua certutil.exe -user (không cần quyền Admin)
 * 3. Tự dọn bộ nhớ đệm WEF cũ của Microsoft Word (%LOCALAPPDATA%\Microsoft\Office\16.0\Wef) để Word luôn nạp bản mới nhất
 */

const crypto = require("node:crypto");
const fs = require("node:fs");
const path = require("node:path");
const { spawnSync } = require("node:child_process");

const CERT_DIR = path.join(__dirname, "certs");

function derLen(len) {
  if (len < 0x80) return Buffer.from([len]);
  const bytes = [];
  let n = len;
  while (n > 0) {
    bytes.unshift(n & 0xff);
    n >>= 8;
  }
  return Buffer.from([0x80 | bytes.length, ...bytes]);
}
function derTag(tag, content) {
  const buf = Buffer.isBuffer(content) ? content : Buffer.concat(content);
  return Buffer.concat([Buffer.from([tag]), derLen(buf.length), buf]);
}
const derSeq = (items) => derTag(0x30, items);
const derSet = (items) => derTag(0x31, items);
const derOctet = (buf) => derTag(0x04, buf);
const derBitStr = (buf) => derTag(0x03, Buffer.concat([Buffer.from([0x00]), buf]));
const derNull = () => Buffer.from([0x05, 0x00]);
const derUtf8 = (str) => derTag(0x0c, Buffer.from(str, "utf8"));
const derContext = (num, content, constructed = true) =>
  derTag((constructed ? 0xa0 : 0x80) | num, content);

function derInt(bufOrNum) {
  let buf = Buffer.isBuffer(bufOrNum)
    ? bufOrNum
    : Buffer.from(bufOrNum === 0 ? [0] : bufOrNum.toString(16).padStart(2, "0"), "hex");
  let i = 0;
  while (i < buf.length - 1 && buf[i] === 0) i++;
  buf = buf.subarray(i);
  if (buf[0] & 0x80) buf = Buffer.concat([Buffer.from([0x00]), buf]);
  return derTag(0x02, buf);
}

function derOid(oidStr) {
  const parts = oidStr.split(".").map(Number);
  const out = [parts[0] * 40 + parts[1]];
  for (let i = 2; i < parts.length; i++) {
    let v = parts[i];
    if (v === 0) {
      out.push(0);
    } else {
      const tmp = [];
      while (v > 0) {
        tmp.unshift(v & 0x7f);
        v >>= 7;
      }
      for (let j = 0; j < tmp.length - 1; j++) tmp[j] |= 0x80;
      out.push(...tmp);
    }
  }
  return derTag(0x06, Buffer.from(out));
}

function derUtcTime(date) {
  const pad = (n) => String(n).padStart(2, "0");
  const y = String(date.getUTCFullYear()).slice(-2);
  const s =
    y +
    pad(date.getUTCMonth() + 1) +
    pad(date.getUTCDate()) +
    pad(date.getUTCHours()) +
    pad(date.getUTCMinutes()) +
    pad(date.getUTCSeconds()) +
    "Z";
  return derTag(0x17, Buffer.from(s, "ascii"));
}

function ensureLocalhostCert(certDir = CERT_DIR) {
  fs.mkdirSync(certDir, { recursive: true });
  const keyPemPath = path.join(certDir, "localhost.key");
  const certPemPath = path.join(certDir, "localhost.crt");
  const certDerPath = path.join(certDir, "localhost.cer");

  if (fs.existsSync(keyPemPath) && fs.existsSync(certPemPath)) {
    return { certDerPath, certPemPath, keyPemPath, created: false };
  }

  const { publicKey, privateKey } = crypto.generateKeyPairSync("rsa", { modulusLength: 2048 });
  const spkiDer = publicKey.export({ type: "spki", format: "der" });
  const keyPem = privateKey.export({ type: "pkcs8", format: "pem" });

  const serialBytes = crypto.randomBytes(12);
  serialBytes[0] &= 0x7f;
  if (serialBytes[0] === 0) serialBytes[0] = 1;

  const sigAlg = derSeq([derOid("1.2.840.113549.1.1.11"), derNull()]);
  const name = derSeq([
    derSet([derSeq([derOid("2.5.4.3"), derUtf8("localhost")])]),
    derSet([derSeq([derOid("2.5.4.10"), derUtf8("PC Dong Thap Offline Addin")])])
  ]);

  const now = new Date();
  const validity = derSeq([
    derUtcTime(new Date(now.getTime() - 24 * 3600 * 1000)),
    derUtcTime(new Date(now.getTime() + 3650 * 24 * 3600 * 1000))
  ]);

  const extBasicConstraints = derSeq([
    derOid("2.5.29.19"),
    Buffer.from([0x01, 0x01, 0xff]),
    derOctet(derSeq([Buffer.from([0x01, 0x01, 0xff])]))
  ]);
  const extKeyUsage = derSeq([
    derOid("2.5.29.15"),
    Buffer.from([0x01, 0x01, 0xff]),
    derOctet(derTag(0x03, Buffer.from([0x02, 0xa4])))
  ]);
  const extEku = derSeq([
    derOid("2.5.29.37"),
    derOctet(derSeq([derOid("1.3.6.1.5.5.7.3.1")]))
  ]);
  const extSan = derSeq([
    derOid("2.5.29.17"),
    derOctet(
      derSeq([
        derContext(2, Buffer.from("localhost", "ascii"), false),
        derContext(7, Buffer.from([127, 0, 0, 1]), false)
      ])
    )
  ]);

  const tbsCert = derSeq([
    derContext(0, derInt(2)),
    derInt(serialBytes),
    sigAlg,
    name,
    validity,
    name,
    spkiDer,
    derContext(3, derSeq([extBasicConstraints, extKeyUsage, extEku, extSan]))
  ]);

  const signer = crypto.createSign("sha256");
  signer.update(tbsCert);
  signer.end();
  const signature = signer.sign(privateKey);

  const certDer = derSeq([tbsCert, sigAlg, derBitStr(signature)]);
  const b64 = certDer.toString("base64").match(/.{1,64}/g).join("\n");
  const certPem = `-----BEGIN CERTIFICATE-----\n${b64}\n-----END CERTIFICATE-----\n`;

  fs.writeFileSync(keyPemPath, keyPem, { mode: 0o600 });
  fs.writeFileSync(certPemPath, certPem);
  fs.writeFileSync(certDerPath, certDer);

  if (process.platform === "win32") {
    spawnSync("certutil.exe", ["-user", "-addstore", "Root", certDerPath], {
      windowsHide: true,
      stdio: "ignore"
    });
  }

  return { certDerPath, certPemPath, keyPemPath, created: true };
}

function clearWefCache() {
  try {
    const localApp = process.env.LOCALAPPDATA;
    if (!localApp) return;
    const wefDir = path.join(localApp, "Microsoft", "Office", "16.0", "Wef");
    if (fs.existsSync(wefDir)) {
      fs.rmSync(wefDir, { recursive: true, force: true });
    }
  } catch (_e) {}
}

if (require.main === module) {
  const { certDerPath, created } = ensureLocalhostCert(CERT_DIR);
  if (process.platform === "win32" && fs.existsSync(certDerPath)) {
    spawnSync("certutil.exe", ["-user", "-addstore", "Root", certDerPath], {
      windowsHide: true,
      stdio: "ignore"
    });
    clearWefCache();
  }
  console.log(
    `[PCĐT Setup] Đã sẵn sàng chứng chỉ SSL (${created ? "vừa tạo mới" : "đã có sẵn"}) & dọn sạch cache WEF của Word.`
  );
}

module.exports = { ensureLocalhostCert, clearWefCache };
