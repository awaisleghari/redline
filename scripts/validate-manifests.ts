/**
 * Validates Office Add-In classic XML manifests in `public/addin/` without external
 * network access:
 * - Strict XML well-formedness (`@xmldom/xmldom` error collector)
 * - Valid UUID `<Id>`
 * - HTTPS-only, non-localhost URLs across `<SourceLocation>`, `<IconUrl>`, `<HighResolutionIconUrl>`, `<SupportUrl>`, `<bt:Url>`, `<bt:Image>`
 * - Every referenced `resid` resolves to a resource defined under `<Resources>`
 * - `<bt:ShortStrings>` <= 32 chars and `<bt:LongStrings>` <= 250 chars
 * - Word manifest declares `<Host Name="Document"/>` and `<Permissions>ReadWriteDocument</Permissions>`
 * - Every icon URL under `https://useredline.dev/addin/...` exists in `public/addin/...` and matches its declared PNG IHDR dimensions
 */
import { existsSync, readdirSync, readFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { DOMParser } from '@xmldom/xmldom';

const UUID_PATTERN = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const PNG_SIG = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];
const ADDIN_ORIGIN_PREFIX = 'https://useredline.dev/addin/';

type XmlDoc = ReturnType<DOMParser['parseFromString']>;
type XmlEl = ReturnType<XmlDoc['getElementsByTagName']>[number];

function localElements(root: XmlDoc | XmlEl, localName: string): XmlEl[] {
  const out: XmlEl[] = [];
  const all = root.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    const el = all[i]!;
    if ((el.localName || el.tagName.split(':').pop()) === localName) {
      out.push(el);
    }
  }
  return out;
}

function readPngSize(filePath: string): { width: number; height: number } | undefined {
  const buf = readFileSync(filePath);
  if (buf.length < 24) return undefined;
  for (let i = 0; i < PNG_SIG.length; i++) {
    if (buf[i] !== PNG_SIG[i]) return undefined;
  }
  return {
    width: buf.readUInt32BE(16),
    height: buf.readUInt32BE(20),
  };
}

function checkHttpsNonLocalUrl(value: string, label: string, errors: string[]): void {
  if (!value) {
    errors.push(`${label}: URL is empty`);
    return;
  }
  let parsed: URL;
  try {
    parsed = new URL(value);
  } catch {
    errors.push(`${label}: invalid URL "${value}"`);
    return;
  }
  if (parsed.protocol !== 'https:') {
    errors.push(`${label}: URL must use HTTPS ("${value}")`);
  }
  if (/^(localhost|127\.0\.0\.1|0\.0\.0\.0|\[::1\])$/i.test(parsed.hostname)) {
    errors.push(`${label}: URL must not point to localhost ("${value}")`);
  }
}

export function validateManifestXml(xml: string, filename: string, repoRoot: string): string[] {
  const errors: string[] = [];
  const parseErrors: string[] = [];

  const parser = new DOMParser({
    onError: (level, message) => {
      if (level === 'error' || level === 'fatalError' || level === 'warning') {
        parseErrors.push(`${level}: ${message}`);
      }
    },
  });

  let doc: XmlDoc;
  try {
    doc = parser.parseFromString(xml, 'text/xml');
  } catch (error) {
    errors.push(`XML parse error: ${error instanceof Error ? error.message : String(error)}`);
    return errors;
  }
  if (parseErrors.length > 0) {
    errors.push(`XML parse error(s): ${parseErrors.join('; ')}`);
    return errors;
  }

  const root = doc.documentElement;
  if (!root || (root.localName || root.tagName) !== 'OfficeApp') {
    errors.push('Root element must be <OfficeApp>');
    return errors;
  }

  // UUID Id
  const idEl = localElements(root, 'Id')[0];
  const idText = idEl?.textContent?.trim() ?? '';
  if (!UUID_PATTERN.test(idText)) {
    errors.push(`<Id> must be a valid UUID (got "${idText}")`);
  }

  const rootType = root.getAttribute('xsi:type');
  const isOutlook = rootType === 'MailApp' || (!rootType && filename.toLowerCase().includes('outlook'));
  const isWord = rootType === 'TaskPaneApp' || (!rootType && filename.toLowerCase().includes('word'));

  // Basic top-level HTTPS URL checks (and presence checks for required elements)
  for (const tag of ['IconUrl', 'HighResolutionIconUrl', 'SupportUrl']) {
    const els = localElements(root, tag);
    if ((tag === 'IconUrl' || tag === 'HighResolutionIconUrl') && els.length === 0) {
      errors.push(`Missing required <${tag}> element`);
    }
    for (const el of els) {
      const val = el.getAttribute('DefaultValue') ?? '';
      checkHttpsNonLocalUrl(val, `<${tag}>`, errors);
      if ((tag === 'IconUrl' || tag === 'HighResolutionIconUrl') && val.startsWith(ADDIN_ORIGIN_PREFIX)) {
        const expectedSize = isOutlook ? (tag === 'IconUrl' ? 64 : 128) : tag === 'IconUrl' ? 32 : 64;
        checkIconFile(val, expectedSize, repoRoot, errors, `<${tag}>`);
      }
    }
  }

  // DefaultSettings SourceLocation (at least one must exist)
  const sourceLocations = localElements(root, 'SourceLocation');
  if (sourceLocations.length === 0) {
    errors.push('Missing required <SourceLocation> element');
  }
  for (const el of sourceLocations) {
    const defaultVal = el.getAttribute('DefaultValue');
    if (defaultVal !== null && defaultVal !== '') {
      checkHttpsNonLocalUrl(defaultVal, '<SourceLocation>', errors);
    }
  }

  // AppDomains entries must be present, HTTPS, and non-localhost.
  const appDomains = localElements(root, 'AppDomain');
  if (appDomains.length === 0) {
    errors.push('Missing required <AppDomain> entry under <AppDomains>');
  }
  for (const el of appDomains) {
    checkHttpsNonLocalUrl(el.textContent?.trim() ?? '', '<AppDomain>', errors);
  }

  // Word-specific requirements
  if (isWord) {
    const hosts = localElements(root, 'Host').map((h) => h.getAttribute('Name'));
    if (!hosts.includes('Document')) {
      errors.push('Word manifest must declare <Host Name="Document"/>');
    }
    const permText = localElements(root, 'Permissions')[0]?.textContent?.trim() ?? '';
    if (permText !== 'ReadWriteDocument') {
      errors.push(`Word manifest must declare <Permissions>ReadWriteDocument</Permissions> (got "${permText}")`);
    }
  }

  // Outlook-specific requirements
  if (isOutlook) {
    if (rootType !== 'MailApp') {
      errors.push(`Outlook manifest root must declare xsi:type="MailApp" (got "${rootType}")`);
    }
    const hosts = localElements(root, 'Host').map((h) => h.getAttribute('Name'));
    if (!hosts.includes('Mailbox')) {
      errors.push('Outlook manifest must declare <Host Name="Mailbox"/>');
    }
    const permText = localElements(root, 'Permissions')[0]?.textContent?.trim() ?? '';
    if (permText !== 'ReadWriteItem') {
      errors.push(`Outlook manifest must declare <Permissions>ReadWriteItem</Permissions> (got "${permText}")`);
    }
    const rules = localElements(root, 'Rule');
    const hasEditRule = rules.some((r) => r.getAttribute('FormType') === 'Edit');
    if (hasEditRule) {
      const formTypes = localElements(root, 'Form').map((f) => f.getAttribute('xsi:type'));
      if (!formTypes.includes('ItemEdit')) {
        errors.push('Outlook manifest declares FormType="Edit" rule without a matching <Form xsi:type="ItemEdit"> in <FormSettings>');
      }
    }
    const extTypes = localElements(root, 'ExtensionPoint').map((e) => e.getAttribute('xsi:type'));
    if (!extTypes.includes('MessageReadCommandSurface')) {
      errors.push('Outlook manifest must declare MessageReadCommandSurface extension point');
    }
    if (!extTypes.includes('MessageComposeCommandSurface')) {
      errors.push('Outlook manifest must declare MessageComposeCommandSurface extension point');
    }
  }

  // Collect Resources IDs
  const imageUrls = new Map<string, string>();
  const urlIds = new Set<string>();
  const shortStringIds = new Set<string>();
  const longStringIds = new Set<string>();

  for (const res of localElements(root, 'Resources')) {
    for (const group of localElements(res, 'Images')) {
      for (const img of localElements(group, 'Image')) {
        const id = img.getAttribute('id');
        const val = img.getAttribute('DefaultValue') ?? '';
        if (id) imageUrls.set(id, val);
        checkHttpsNonLocalUrl(val, `<bt:Image id="${id ?? ''}">`, errors);
      }
    }
    for (const group of localElements(res, 'Urls')) {
      for (const urlEl of localElements(group, 'Url')) {
        const id = urlEl.getAttribute('id');
        const val = urlEl.getAttribute('DefaultValue') ?? '';
        if (id) urlIds.add(id);
        checkHttpsNonLocalUrl(val, `<bt:Url id="${id ?? ''}">`, errors);
      }
    }
    for (const group of localElements(res, 'ShortStrings')) {
      for (const strEl of localElements(group, 'String')) {
        const id = strEl.getAttribute('id');
        const val = strEl.getAttribute('DefaultValue') ?? '';
        if (id) shortStringIds.add(id);
        if (val.length > 32) {
          errors.push(`ShortString "${id ?? ''}" exceeds 32 characters (${val.length}): "${val}"`);
        }
      }
    }
    for (const group of localElements(res, 'LongStrings')) {
      for (const strEl of localElements(group, 'String')) {
        const id = strEl.getAttribute('id');
        const val = strEl.getAttribute('DefaultValue') ?? '';
        if (id) longStringIds.add(id);
        if (val.length > 250) {
          errors.push(`LongString "${id ?? ''}" exceeds 250 characters (${val.length})`);
        }
      }
    }
  }

  const allResIds = new Set<string>([
    ...imageUrls.keys(),
    ...urlIds,
    ...shortStringIds,
    ...longStringIds,
  ]);

  // Verify every resid attribute resolves & validate PNG icon dimensions.
  const all = root.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    const el = all[i]!;
    const resid = el.getAttribute('resid');
    if (resid && !allResIds.has(resid)) {
      errors.push(`<${el.tagName}> references unknown resid="${resid}"`);
    }
    const local = el.localName || el.tagName.split(':').pop();
    if (local === 'Image' && resid && el.getAttribute('size')) {
      const expectedSize = Number(el.getAttribute('size'));
      const url = imageUrls.get(resid);
      if (url && url.startsWith(ADDIN_ORIGIN_PREFIX) && Number.isFinite(expectedSize)) {
        checkIconFile(url, expectedSize, repoRoot, errors, `<bt:Image size="${expectedSize}" resid="${resid}">`);
      }
    }
  }

  return errors;
}

function checkIconFile(
  url: string,
  expectedSize: number,
  repoRoot: string,
  errors: string[],
  label: string,
): void {
  const rel = url.slice(ADDIN_ORIGIN_PREFIX.length);
  const diskPath = join(repoRoot, 'public', 'addin', rel);
  if (!existsSync(diskPath)) {
    errors.push(`${label}: missing icon file on disk at public/addin/${rel}`);
    return;
  }
  const dims = readPngSize(diskPath);
  if (!dims) {
    errors.push(`${label}: icon file public/addin/${rel} is not a valid PNG`);
    return;
  }
  if (dims.width !== expectedSize || dims.height !== expectedSize) {
    errors.push(`${label}: icon public/addin/${rel} is ${dims.width}x${dims.height}, expected ${expectedSize}x${expectedSize}`);
  }
}

function extractManifestId(xml: string): string | undefined {
  try {
    const parser = new DOMParser({ onError: () => {} });
    const doc = parser.parseFromString(xml, 'text/xml');
    const root = doc.documentElement;
    if (!root) return undefined;
    const idText = localElements(root, 'Id')[0]?.textContent?.trim();
    return idText || undefined;
  } catch {
    return undefined;
  }
}

export function validateManifestFile(filePath: string, repoRoot: string): string[] {
  const xml = readFileSync(filePath, 'utf8');
  return validateManifestXml(xml, filePath, repoRoot).map((err) => `${filePath}: ${err}`);
}

export function validateAllManifests(repoRoot: string): { checked: string[]; errors: string[] } {
  const dir = join(repoRoot, 'public', 'addin');
  if (!existsSync(dir)) {
    return { checked: [], errors: [`Manifest directory missing: ${dir}`] };
  }
  const files = readdirSync(dir)
    .filter((f) => f.endsWith('-manifest.xml') || f.endsWith('.xml'))
    .sort();
  if (files.length === 0) {
    return { checked: [], errors: [`No manifest XML files found in ${dir}`] };
  }
  const checked: string[] = [];
  const errors: string[] = [];
  const seenIds = new Map<string, string>();
  for (const file of files) {
    const full = join(dir, file);
    checked.push(join('public', 'addin', file));
    errors.push(...validateManifestFile(full, repoRoot));
    const rawId = extractManifestId(readFileSync(full, 'utf8'));
    if (rawId) {
      const id = rawId.toLowerCase();
      const prev = seenIds.get(id);
      if (prev) {
        errors.push(`Duplicate manifest <Id> "${rawId}" found in ${prev} and ${file}`);
      } else {
        seenIds.set(id, file);
      }
    }
  }
  return { checked, errors };
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const repoRoot = join(dirname(fileURLToPath(import.meta.url)), '..');
  const { checked, errors } = validateAllManifests(repoRoot);
  if (errors.length > 0) {
    console.error(`Manifest validation FAILED:\n- ${errors.join('\n- ')}`);
    process.exit(1);
  }
  console.log(`Manifest validation passed for ${checked.length} manifest(s): ${checked.join(', ')}`);
}
