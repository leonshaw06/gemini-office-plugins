import fs from 'node:fs';
import path from 'node:path';
import zlib from 'node:zlib';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, '..');
const manifestsDir = path.join(rootDir, 'manifests');
const assetsDir = path.join(rootDir, 'packages', 'addin', 'public', 'assets');

const BASE_URL = process.env.ADDIN_BASE_URL || 'https://localhost:3443';
const ICON_PREFIX = 'gemini-app';

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c ^= buf[i];
    for (let k = 0; k < 8; k++) {
      c = (c >>> 1) ^ (0xedb88320 & -(c & 1));
    }
  }
  return (c ^ 0xffffffff) >>> 0;
}

function pngChunk(type, data) {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length, 0);
  const typeBuf = Buffer.from(type, 'ascii');
  const crcBuf = Buffer.alloc(4);
  crcBuf.writeUInt32BE(crc32(Buffer.concat([typeBuf, data])), 0);
  return Buffer.concat([len, typeBuf, data, crcBuf]);
}

function lerp(a, b, t) {
  return a + (b - a) * t;
}

function smoothstep(edge0, edge1, x) {
  const t = Math.max(0, Math.min(1, (x - edge0) / (edge1 - edge0)));
  return t * t * (3 - 2 * t);
}

function lerpColor(c1, c2, t) {
  return [lerp(c1[0], c2[0], t), lerp(c1[1], c2[1], t), lerp(c1[2], c2[2], t)];
}

/**
 * Renders the official-style 2025/2026 Google Gemini 4-color desktop app icon:
 * - Clean transparent background (blends natively on Word/Excel/PPT ribbons)
 * - Bold, plump 4-point Gemini sparkle with softly rounded tips (crisp even at 16px & 32px)
 * - Vibrant Google 4-color gradient: Blue (#4285F4) right/center, Red (#EA4335) top,
 *   Yellow (#FBBC04) left, Green (#34A853) bottom — zero muddy center.
 */
function sampleGeminiAppIcon(u, v) {
  // Scale slightly so 92% of canvas is filled cleanly with small safe margin
  const x = u / 0.92;
  const y = v / 0.92;
  const ax = Math.abs(x);
  const ay = Math.abs(y);

  // Outer bounding rounded tips (max extent ~1.0)
  if (ax > 1.04 || ay > 1.04) return [0, 0, 0, 0];

  // Authentic Gemini sparkle SDF: intersection of rounded outer diamond/cross with 4 circular cutouts
  // Cutout circle centered at (1.02, 1.02) with radius 0.935 gives plump, balanced Gemini curves
  const cx = 1.02;
  const cy = 1.02;
  const rc = 0.935;
  const dCutout = rc - Math.hypot(ax - cx, ay - cy); // negative inside star, positive inside cutout

  // Smooth rounded tip cap so points are softly rounded (like Google's 2025 Gemini icon) rather than 1px spikes
  const tipCapR = 0.085;
  const tipDist = Math.hypot(Math.max(ax - (1.0 - tipCapR), 0), Math.max(ay - (1.0 - tipCapR), 0)) - tipCapR;
  const dBox = Math.max(ax - 1.0, ay - 1.0);
  const sdf = Math.max(dCutout, dBox, tipDist > 0 && (ax > 0.85 || ay > 0.85) ? tipDist * 0.4 : -1);

  // Softly round sharp tips by taking smooth-max with small circle at tips
  const tipTop = Math.hypot(ax, Math.max(ay - 0.92, 0)) - 0.08;
  const tipSide = Math.hypot(Math.max(ax - 0.92, 0), ay) - 0.08;
  const inTipZone = ax > 0.88 || ay > 0.88;
  const finalSdf = inTipZone ? Math.max(dCutout, Math.min(tipTop, tipSide)) : dCutout;

  if (finalSdf > 0 || sdf > 0.05) {
    return [0, 0, 0, 0];
  }

  // Vivid Google 4-color palette (Blue, Red, Yellow, Green)
  const BLUE = [66, 133, 244];    // #4285F4
  const RED = [234, 67, 53];      // #EA4335
  const YELLOW = [251, 188, 4];   // #FBBC04
  const GREEN = [52, 168, 83];    // #34A853

  // Start with rich Google Blue base (right lobe & center-right)
  let color = [...BLUE];

  // Top lobe -> Google Red (#EA4335)
  const redMask = smoothstep(-0.08, -0.68, y) * smoothstep(0.55, -0.35, x);
  color = lerpColor(color, RED, redMask);

  // Bottom lobe -> Google Green (#34A853)
  const greenMask = smoothstep(0.08, 0.68, y) * smoothstep(0.55, -0.35, x);
  color = lerpColor(color, GREEN, greenMask);

  // Left lobe -> Google Yellow (#FBBC04) smoothly bridging Red (top) and Green (bottom)
  const yellowMask = smoothstep(-0.05, -0.68, x) * smoothstep(0.68, 0.0, Math.abs(y));
  color = lerpColor(color, YELLOW, yellowMask);

  // Reinforce crisp Google Blue on the right lobe
  const blueBoost = smoothstep(0.15, 0.72, x);
  color = lerpColor(color, BLUE, blueBoost * 0.85);

  return [color[0], color[1], color[2], 255];
}

function createGeminiAppPng(size) {
  const raw = Buffer.alloc(size * (size * 4 + 1));
  const ss = 4; // 4x4 supersampling

  for (let y = 0; y < size; y++) {
    const rowStart = y * (size * 4 + 1);
    raw[rowStart] = 0;
    for (let x = 0; x < size; x++) {
      let rAcc = 0;
      let gAcc = 0;
      let bAcc = 0;
      let aAcc = 0;

      for (let sy = 0; sy < ss; sy++) {
        for (let sx = 0; sx < ss; sx++) {
          const px = x + (sx + 0.5) / ss;
          const py = y + (sy + 0.5) / ss;
          const u = (px / size) * 2 - 1;
          const v = (py / size) * 2 - 1;
          const [sr, sg, sb, sa] = sampleGeminiAppIcon(u, v);
          const alphaNorm = sa / 255;
          rAcc += sr * alphaNorm;
          gAcc += sg * alphaNorm;
          bAcc += sb * alphaNorm;
          aAcc += sa;
        }
      }

      const samples = ss * ss;
      const avgA = aAcc / samples;
      const idx = rowStart + 1 + x * 4;
      if (avgA <= 0.5) {
        raw[idx] = 0;
        raw[idx + 1] = 0;
        raw[idx + 2] = 0;
        raw[idx + 3] = 0;
      } else {
        const invAlpha = samples / (aAcc / 255);
        raw[idx] = Math.min(255, Math.round((rAcc / samples) * invAlpha));
        raw[idx + 1] = Math.min(255, Math.round((gAcc / samples) * invAlpha));
        raw[idx + 2] = Math.min(255, Math.round((bAcc / samples) * invAlpha));
        raw[idx + 3] = Math.min(255, Math.round(avgA));
      }
    }
  }

  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(size, 0);
  ihdr.writeUInt32BE(size, 4);
  ihdr[8] = 8;
  ihdr[9] = 6;
  ihdr[10] = 0;
  ihdr[11] = 0;
  ihdr[12] = 0;

  const signature = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);
  const compressed = zlib.deflateSync(raw, { level: 9 });

  return Buffer.concat([
    signature,
    pngChunk('IHDR', ihdr),
    pngChunk('IDAT', compressed),
    pngChunk('IEND', Buffer.alloc(0)),
  ]);
}

function generateIcons() {
  fs.mkdirSync(assetsDir, { recursive: true });
  for (const size of [16, 32, 64, 80, 128]) {
    const png = createGeminiAppPng(size);
    fs.writeFileSync(path.join(assetsDir, `${ICON_PREFIX}-${size}.png`), png);
    // Also overwrite legacy icon-* filenames for compatibility
    fs.writeFileSync(path.join(assetsDir, `icon-${size}.png`), png);
  }
}

const HOST_DEFS = {
  word: { name: 'Document', suffix: 'Word', label: 'Gemini Word' },
  excel: { name: 'Workbook', suffix: 'Excel', label: 'Gemini Excel' },
  ppt: { name: 'Presentation', suffix: 'PPT', label: 'Gemini PPT' },
};

const MANIFEST_TARGETS = [
  {
    file: 'manifest.all.xml',
    id: 'a7f82b30-4c9d-4e5b-9f11-88a6c0de0001',
    displayName: 'Gemini Office',
    hosts: ['word', 'excel', 'ppt'],
  },
  {
    file: 'manifest.word.xml',
    id: 'a7f82b30-4c9d-4e5b-9f11-88a6c0de0002',
    displayName: 'Gemini Word',
    hosts: ['word'],
  },
  {
    file: 'manifest.excel.xml',
    id: 'a7f82b30-4c9d-4e5b-9f11-88a6c0de0003',
    displayName: 'Gemini Excel',
    hosts: ['excel'],
  },
  {
    file: 'manifest.ppt.xml',
    id: 'a7f82b30-4c9d-4e5b-9f11-88a6c0de0004',
    displayName: 'Gemini PPT',
    hosts: ['ppt'],
  },
];

function renderHostOverride(hostKey) {
  const def = HOST_DEFS[hostKey];
  return `      <Host xsi:type="${def.name}">
        <DesktopFormFactor>
          <GetStarted>
            <Title resid="GetStarted.Title" />
            <Description resid="GetStarted.Description" />
            <LearnMoreUrl resid="GetStarted.LearnMoreUrl" />
          </GetStarted>
          <FunctionFile resid="Commands.Url" />
          <ExtensionPoint xsi:type="PrimaryCommandSurface">
            <OfficeTab id="TabHome">
              <Group id="GeminiOffice.Group.${def.suffix}">
                <Label resid="CommandsGroup.Label" />
                <Icon>
                  <bt:Image size="16" resid="Icon.16x16" />
                  <bt:Image size="32" resid="Icon.32x32" />
                  <bt:Image size="80" resid="Icon.80x80" />
                </Icon>
                <Control xsi:type="Button" id="GeminiOffice.OpenPane.${def.suffix}">
                  <Label resid="TaskpaneButton.Label" />
                  <Supertip>
                    <Title resid="TaskpaneButton.Label" />
                    <Description resid="TaskpaneButton.Tooltip" />
                  </Supertip>
                  <Icon>
                    <bt:Image size="16" resid="Icon.16x16" />
                    <bt:Image size="32" resid="Icon.32x32" />
                    <bt:Image size="80" resid="Icon.80x80" />
                  </Icon>
                  <Action xsi:type="ShowTaskpane">
                    <TaskpaneId>GeminiOfficeTaskpane</TaskpaneId>
                    <SourceLocation resid="Taskpane.Url" />
                  </Action>
                </Control>
              </Group>
            </OfficeTab>
          </ExtensionPoint>
        </DesktopFormFactor>
      </Host>`;
}

function renderManifest(target) {
  const baseHosts = target.hosts.map((k) => `    <Host Name="${HOST_DEFS[k].name}" />`).join('\n');
  const overrideHosts = target.hosts.map(renderHostOverride).join('\n');

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<OfficeApp
  xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"
  xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
  xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0"
  xmlns:ov="http://schemas.microsoft.com/office/taskpaneappversionoverrides"
  xsi:type="TaskPaneApp">
  <Id>${target.id}</Id>
  <Version>1.0.2.0</Version>
  <ProviderName>Gemini Office Plugins</ProviderName>
  <DefaultLocale>en-US</DefaultLocale>
  <DisplayName DefaultValue="${target.displayName}" />
  <Description DefaultValue="Gemini &amp; Multi-Model AI Agent Add-in for Word, Excel, and PowerPoint" />
  <IconUrl DefaultValue="${BASE_URL}/assets/${ICON_PREFIX}-32.png" />
  <HighResolutionIconUrl DefaultValue="${BASE_URL}/assets/${ICON_PREFIX}-64.png" />
  <SupportUrl DefaultValue="${BASE_URL}/taskpane.html" />
  <AppDomains>
    <AppDomain>${BASE_URL}</AppDomain>
  </AppDomains>
  <Hosts>
${baseHosts}
  </Hosts>
  <DefaultSettings>
    <SourceLocation DefaultValue="${BASE_URL}/taskpane.html" />
  </DefaultSettings>
  <Permissions>ReadWriteDocument</Permissions>
  <VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Hosts>
${overrideHosts}
    </Hosts>
    <Resources>
      <bt:Images>
        <bt:Image id="Icon.16x16" DefaultValue="${BASE_URL}/assets/${ICON_PREFIX}-16.png" />
        <bt:Image id="Icon.32x32" DefaultValue="${BASE_URL}/assets/${ICON_PREFIX}-32.png" />
        <bt:Image id="Icon.80x80" DefaultValue="${BASE_URL}/assets/${ICON_PREFIX}-80.png" />
      </bt:Images>
      <bt:Urls>
        <bt:Url id="GetStarted.LearnMoreUrl" DefaultValue="${BASE_URL}/taskpane.html" />
        <bt:Url id="Commands.Url" DefaultValue="${BASE_URL}/commands.html" />
        <bt:Url id="Taskpane.Url" DefaultValue="${BASE_URL}/taskpane.html" />
      </bt:Urls>
      <bt:ShortStrings>
        <bt:String id="GetStarted.Title" DefaultValue="${target.displayName} 已就绪" />
        <bt:String id="CommandsGroup.Label" DefaultValue="Gemini" />
        <bt:String id="TaskpaneButton.Label" DefaultValue="Gemini" />
      </bt:ShortStrings>
      <bt:LongStrings>
        <bt:String id="GetStarted.Description" DefaultValue="点击「开始」选项卡中的 Gemini，使用 Gemini 或兼容模型智能编辑当前文档。" />
        <bt:String id="TaskpaneButton.Tooltip" DefaultValue="打开 Gemini 办公侧边栏（支持原位修订、公式审计、原生幻灯片生成与跨应用工作区）" />
      </bt:LongStrings>
    </Resources>
  </VersionOverrides>
</OfficeApp>
`;
}

generateIcons();
fs.mkdirSync(manifestsDir, { recursive: true });
const catalogDir = path.join(manifestsDir, 'catalog');
fs.mkdirSync(catalogDir, { recursive: true });
for (const target of MANIFEST_TARGETS) {
  const xml = renderManifest(target);
  fs.writeFileSync(path.join(manifestsDir, target.file), xml, 'utf8');
  if (target.file === 'manifest.all.xml') {
    fs.writeFileSync(path.join(catalogDir, target.file), xml, 'utf8');
  }
}
console.log(`Generated Gemini 4-color PNG icons in ${assetsDir}`);
console.log(`Generated ${MANIFEST_TARGETS.length} manifests in ${manifestsDir} (baseUrl=${BASE_URL})`);
console.log(`Synced Trusted Catalog manifest to ${path.join(catalogDir, 'manifest.all.xml')}`);
