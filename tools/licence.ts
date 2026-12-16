/**
 * Issues DreadSheet Pro licence keys by hand (Phase 2 item 3). Runs on the
 * owner's computer only: nothing in src/ imports it, so neither this file nor
 * a private key is ever part of the site.
 *
 *   npm run licence -- keygen
 *   npm run licence -- issue --plan founding --name "Priya Shah"
 *   npm run licence -- check DREAD1.…
 *   npm run licence -- list
 *
 * The private key and the list of issued licences live in a folder outside the
 * repository (default: .dreadsheet in your home folder; change it with --dir).
 * Whoever holds the private key can make working licence keys: back it up
 * somewhere safe, and never commit or send it.
 */
import { createPrivateKey, createPublicKey, generateKeyPairSync, type KeyObject, sign } from "node:crypto";
import { appendFileSync, existsSync, mkdirSync, readFileSync, realpathSync, writeFileSync } from "node:fs";
import { homedir } from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { parseArgs } from "node:util";
import { STOREFRONT } from "../src/components/site/storefront";
import { asLicencePayload, checkLicence, isIsoDate, LICENCE_PLANS, type LicencePayload, type LicencePlan, licenceText, toBase64Url } from "../src/core/licence";
import { LICENCE_PUBLIC_KEYS } from "../src/core/licence-public-keys";

const KEY_FILE = "licence-signing-key.pem";
const LIST_FILE = "issued-licences.jsonl";
/** A yearly key works this many days past the paid year, so a renewal has time to arrive by hand. */
const RENEWAL_DAYS = 14;
const NUMBER_PREFIX: Readonly<Record<LicencePlan, string>> = { founding: "F", lifetime: "L", yearly: "Y" };

/** A mistake the owner can fix: printed as one line, without a stack. */
class UsageError extends Error {}

/** A new Ed25519 private key as PKCS#8 PEM. */
export function newSigningKey(): string {
  return generateKeyPairSync("ed25519").privateKey.export({ type: "pkcs8", format: "pem" }).toString();
}

function privateKeyOf(pem: string): KeyObject {
  const key = createPrivateKey(pem);
  if (key.asymmetricKeyType !== "ed25519") throw new UsageError("The signing key file does not hold an Ed25519 key.");
  return key;
}

/** The public half as the app stores it: base64url of the 32 raw bytes, the end of the SPKI form. */
export function publicKeyText(pem: string): string {
  const spki = createPublicKey(privateKeyOf(pem)).export({ type: "spki", format: "der" });
  return toBase64Url(new Uint8Array(spki.subarray(spki.length - 32)));
}

/** The licence key for `payload`, signed with the private key `pem`. */
export function issueLicence(payload: LicencePayload, pem: string): string {
  const checked = asLicencePayload(payload);
  if (checked === undefined) throw new UsageError("A licence needs an id, a plan, a name of at most 200 characters, and real dates (YYYY-MM-DD).");
  const text = licenceText(checked);
  return `${text}.${toBase64Url(new Uint8Array(sign(null, Buffer.from(text, "utf8"), privateKeyOf(pem))))}`;
}

/** `iso` moved by whole years, then days. 29 February of a common year is 1 March. */
export function addTime(iso: string, years: number, days: number): string {
  const [year, month, day] = iso.split("-").map(Number);
  return new Date(Date.UTC(year + years, month - 1, day + days)).toISOString().slice(0, 10);
}

/** Today's date on this computer. */
function today(): string {
  const now = new Date();
  return new Date(Date.UTC(now.getFullYear(), now.getMonth(), now.getDate())).toISOString().slice(0, 10);
}

interface Issued extends LicencePayload {
  readonly key: string;
}

function issuedLicences(dir: string): Issued[] {
  const file = path.join(dir, LIST_FILE);
  if (!existsSync(file)) return [];
  return readFileSync(file, "utf8")
    .split("\n")
    .filter((line) => line.trim() !== "")
    .map((line) => JSON.parse(line) as Issued);
}

/** "F-001", one above the highest number used for this plan. */
export function nextId(plan: LicencePlan, used: readonly string[]): string {
  const prefix = NUMBER_PREFIX[plan];
  const highest = used.reduce((top, id) => {
    const match = new RegExp(`^${prefix}-(\\d+)$`).exec(id);
    return match === null ? top : Math.max(top, Number(match[1]));
  }, 0);
  return `${prefix}-${String(highest + 1).padStart(3, "0")}`;
}

/** The folder for the private key: refused inside the repository, where it could be committed. */
function keyFolder(option: string | undefined): string {
  const dir = path.resolve(option ?? path.join(homedir(), ".dreadsheet"));
  const repo = realpathSync(fileURLToPath(new URL("..", import.meta.url)));
  const inside = path.relative(repo, dir);
  if (inside === "" || (!inside.startsWith("..") && !path.isAbsolute(inside))) {
    throw new UsageError(`${dir} is inside the repository. Keep the signing key outside it, so it can never be committed.`);
  }
  return dir;
}

function readSigningKey(dir: string): string {
  const file = path.join(dir, KEY_FILE);
  if (!existsSync(file)) throw new UsageError(`No signing key at ${file}. Make one with: npm run licence -- keygen`);
  return readFileSync(file, "utf8");
}

function keygen(dir: string): void {
  const file = path.join(dir, KEY_FILE);
  // Replacing the key would strand every licence already issued with it.
  if (existsSync(file)) throw new UsageError(`${file} already exists and is left alone. Move it away first if you really want a new signing key.`);
  mkdirSync(dir, { recursive: true });
  const pem = newSigningKey();
  writeFileSync(file, pem, { mode: 0o600, flag: "wx" });
  console.log(`Private key written to ${file}`);
  console.log("Back it up somewhere safe. Anyone who has it can make licence keys, and without it you cannot issue more.");
  console.log(`Public key: ${publicKeyText(pem)}`);
  console.log("Add the public key to LICENCE_PUBLIC_KEYS in src/core/licence-public-keys.ts, then build the site.");
}

interface IssueOptions {
  readonly plan?: string;
  readonly name?: string;
  readonly id?: string;
  readonly issued?: string;
  readonly expires?: string;
  readonly out?: string;
}

function issue(dir: string, options: IssueOptions): void {
  const plan = LICENCE_PLANS.find((known) => known === options.plan);
  if (plan === undefined) throw new UsageError(`--plan must be one of: ${LICENCE_PLANS.join(", ")}`);
  if (options.name === undefined) throw new UsageError('--name is missing: who the licence is for, as in --name "Priya Shah"');
  const pem = readSigningKey(dir);
  if (!LICENCE_PUBLIC_KEYS.includes(publicKeyText(pem))) {
    throw new UsageError("This signing key is not in src/core/licence-public-keys.ts, so DreadSheet would refuse the licence. Add its public key first.");
  }
  const before = issuedLicences(dir);
  if (plan === "founding" && before.filter((licence) => licence.plan === "founding").length >= STOREFRONT.foundingLimit) {
    throw new UsageError(`All ${STOREFRONT.foundingLimit} founding licences are issued. Use --plan lifetime.`);
  }
  const id = options.id ?? nextId(plan, before.map((licence) => licence.id));
  if (before.some((licence) => licence.id === id)) throw new UsageError(`${id} is already issued. "npm run licence -- list" shows it.`);
  const issued = options.issued ?? today();
  if (!isIsoDate(issued)) throw new UsageError("--issued must be a date such as 2026-12-31");
  const expires = options.expires ?? (plan === "yearly" ? addTime(issued, 1, RENEWAL_DAYS) : undefined);
  if (expires !== undefined && (!isIsoDate(expires) || expires < issued)) throw new UsageError("--expires must be a date such as 2027-12-31, on or after the issue date");
  const licence: LicencePayload = { id, plan, name: options.name.trim(), issued, ...(expires === undefined ? {} : { expires }) };
  const key = issueLicence(licence, pem);
  // The same check the app runs, on the key exactly as the buyer gets it.
  const checked = checkLicence(key, LICENCE_PUBLIC_KEYS, issued);
  if (!checked.ok) throw new Error(`The new key does not check out: ${checked.message}`);
  appendFileSync(path.join(dir, LIST_FILE), `${JSON.stringify({ ...licence, key } satisfies Issued)}\n`, { mode: 0o600 });
  console.log(`${id} · ${plan} · ${licence.name} · issued ${issued}${expires === undefined ? "" : ` · works until ${expires}`}`);
  if (options.out === undefined) {
    console.log(key);
  } else {
    writeFileSync(options.out, `${key}\n`);
    console.log(`Key written to ${path.resolve(options.out)}`);
  }
}

const HELP = `Issues DreadSheet Pro licence keys.

  npm run licence -- keygen
  npm run licence -- issue --plan founding|lifetime|yearly --name "Name"
                           [--id ORDER] [--expires YYYY-MM-DD] [--issued YYYY-MM-DD] [--out FILE]
  npm run licence -- check KEY
  npm run licence -- list

  --dir FOLDER   where the private key and the list of issued licences are (default: .dreadsheet in your home folder)`;

function main(argv: readonly string[]): void {
  const { values, positionals } = parseArgs({
    args: [...argv],
    allowPositionals: true,
    options: {
      dir: { type: "string" },
      plan: { type: "string" },
      name: { type: "string" },
      id: { type: "string" },
      issued: { type: "string" },
      expires: { type: "string" },
      out: { type: "string" },
      help: { type: "boolean", short: "h" },
    },
  });
  const [command, argument] = positionals;
  if (values.help === true || command === undefined) {
    console.log(HELP);
    return;
  }
  if (command === "check") {
    if (argument === undefined) throw new UsageError("Give the key to check: npm run licence -- check DREAD1.…");
    const checked = checkLicence(argument, LICENCE_PUBLIC_KEYS, today());
    if (!checked.ok) throw new UsageError(checked.message);
    const { id, plan, name, issued, expires } = checked.licence;
    console.log(`Valid: ${id} · ${plan} · ${name} · issued ${issued}${expires === undefined ? "" : ` · works until ${expires}`}`);
    return;
  }
  const dir = keyFolder(values.dir);
  if (command === "keygen") keygen(dir);
  else if (command === "issue") issue(dir, values);
  else if (command === "list") {
    const all = issuedLicences(dir);
    for (const { id, plan, name, issued, expires, key } of all) console.log(`${id} · ${plan} · ${name} · issued ${issued}${expires === undefined ? "" : ` · works until ${expires}`}\n  ${key}`);
    console.log(`${all.length} issued`);
  } else throw new UsageError(`Unknown command "${command}".\n\n${HELP}`);
}

// Only when run as a script: tests import the functions above.
if (process.argv[1] !== undefined && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  try {
    main(process.argv.slice(2));
  } catch (error) {
    console.error(error instanceof UsageError || (error instanceof TypeError && "code" in error) ? error.message : error);
    process.exitCode = 1;
  }
}
