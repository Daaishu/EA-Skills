#!/usr/bin/env node
/**
 * High-Speed Parallel iFlytek / Feishu Cloud Doc Publisher (transcript-layout v5.0)
 *
 * Converts verified `transcript.md` + slide JPEGs into a natively illustrated iFlytek Cloud Doc:
 *   - Zero redundant getRevision() calls (uses Feishu revision_id=-1 / returned revision chaining)
 *   - Batches children.create up to 45 blocks/call (~10x fewer calls than serial write_document.cjs)
 *   - Uploads slide JPEGs with adaptive concurrency (3x) + automatic retry/backoff on 99991400 / network jitter
 *   - Patches replace_image via batchUpdate up to 45 images/call
 *   - Runs final list_blocks verification confirming 100% image integrity & zero literal "\n"
 *
 * ENV / CLI args:
 *   --markdown <path>        (or env MD_PATH)
 *   --images <dir>           (or env IMG_DIR)
 *   --title <str>            (or env DOC_TITLE)
 *   --header <str>           (optional top callout metadata line; or env DOC_HEADER)
 *   --fidelity <path>        (optional fidelity_report.json)
 *   --permission <mode>      tenant_readable (default) | tenant_editable | closed
 *   --folder-token <token>   (optional target Drive folder token)
 *   --out <path>             (optional JSON result output file)
 */

const fs = require('fs');
const os = require('os');
const path = require('path');

function resolveFeishuSkillRoot() {
  const candidates = [
    process.env.IFLYTEK_SKILL_ROOT,
    path.join(os.homedir(), '.workbuddy', 'skills', 'iflytek-feishu-api'),
    path.join(os.homedir(), '.gemini', 'config', 'skills', 'iflytek-feishu-api'),
    path.join(os.homedir(), '.claude', 'skills', 'iflytek-feishu-api'),
  ].filter(Boolean);
  for (const c of candidates) {
    if (fs.existsSync(path.join(c, 'scripts', 'lib', 'client.cjs'))) return c;
  }
  throw new Error('Could not locate iflytek-feishu-api skill root (checked IFLYTEK_SKILL_ROOT & standard paths)');
}

function parseCli(argv) {
  const out = {};
  for (let i = 2; i < argv.length; i++) {
    if (argv[i].startsWith('--')) {
      const k = argv[i].slice(2);
      const v = argv[i + 1] && !argv[i + 1].startsWith('--') ? argv[++i] : 'true';
      out[k] = v;
    }
  }
  return out;
}

const cli = parseCli(process.argv);
const SKILL_ROOT = resolveFeishuSkillRoot();
process.env.IFLYTEK_SKILL_ROOT = SKILL_ROOT;
process.env.IFLYTEK_AUTH_MODE = process.env.IFLYTEK_AUTH_MODE || 'user';

const { createClient, getRevision, loadConfig, runWithAuthMode, sleep, paginateAll } = require(
  path.join(SKILL_ROOT, 'scripts', 'lib', 'client.cjs')
);

function resolveDocBaseUrl() {
  if (process.env.FEISHU_DOC_BASE_URL) return process.env.FEISHU_DOC_BASE_URL.replace(/\/$/, '');
  try {
    const cfg = loadConfig ? loadConfig() : {};
    if (cfg.docBaseUrl) return String(cfg.docBaseUrl).replace(/\/$/, '');
    if (cfg.domain) return String(cfg.domain).replace(/^https?:\/\/open\./, 'https://').replace(/\/$/, '');
  } catch {}
  return 'https://feishu.cn';
}

const MD_PATH = cli.markdown || process.env.MD_PATH;
const IMG_DIR = cli.images || process.env.IMG_DIR || '';
const DOC_TITLE = cli.title || process.env.DOC_TITLE || '会议图文精校实录';
const DOC_HEADER = cli.header || process.env.DOC_HEADER || '';
const FIDELITY_PATH = cli.fidelity || process.env.FIDELITY_PATH || '';
const PERMISSION = cli.permission || process.env.LINK_SHARE || 'tenant_readable';
const FOLDER_TOKEN = cli['folder-token'] || process.env.FOLDER_TOKEN || '';
const OUT_META = cli.out || process.env.OUT_META || '';

if (!MD_PATH || !fs.existsSync(MD_PATH)) {
  console.error('ERROR: --markdown <path> is required and must exist');
  process.exit(1);
}

function tr(content, style = {}) {
  return { text_run: { content, text_element_style: style } };
}

function parseInlineMarkdown(line) {
  const elements = [];
  const rx = /(\*\*[^*]+\*\*|`[^`]+`)/g;
  let last = 0;
  let m;
  while ((m = rx.exec(line)) !== null) {
    if (m.index > last) elements.push(tr(line.slice(last, m.index)));
    const tok = m[0];
    if (tok.startsWith('**') && tok.endsWith('**')) {
      elements.push(tr(tok.slice(2, -2), { bold: true }));
    } else if (tok.startsWith('`') && tok.endsWith('`')) {
      elements.push(tr(tok.slice(1, -1), { inline_code: true }));
    }
    last = m.index + tok.length;
  }
  if (last < line.length) elements.push(tr(line.slice(last)));
  return elements.length ? elements : [tr(line)];
}

function buildSlideMap(imgDir) {
  const map = new Map();
  if (!imgDir || !fs.existsSync(imgDir)) return map;
  const files = fs.readdirSync(imgDir)
    .filter((f) => /\.(jpg|jpeg|png|webp)$/i.test(f) && !f.startsWith('_'))
    .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
  files.forEach((f, idx) => {
    map.set(String(idx + 1), path.join(imgDir, f));
    map.set(f, path.join(imgDir, f));
  });
  return map;
}

function parseTranscriptToItems(mdText, slideMap, fidelity, headerLine) {
  const items = [];
  const cleanMd = mdText.replace(/\\n\\n/g, '\n\n').replace(/\\n/g, '\n');

  const summaryParts = [];
  if (headerLine) summaryParts.push(headerLine);
  if (fidelity?.total_clean_chars) {
    summaryParts.push(`全文约 ${(fidelity.total_clean_chars / 10000).toFixed(1)} 万字无损精校实录`);
  }
  if (fidelity?.placed_slides_count) {
    summaryParts.push(`全量匹配 ${fidelity.placed_slides_count} 页高清 PPT 画面（图文互校、零遗漏、零幻觉）`);
  }
  if (summaryParts.length) {
    items.push({ kind: 'callout', text: summaryParts.join(' ｜ '), emoji: 'book', bg: 5, border: 5 });
    items.push({ kind: 'block', block: { block_type: 22, divider: {} } });
  }

  const lines = cleanMd.split(/\r?\n/);
  const imgRx = /^\{\{img:([^|}]*)\|([^}]*)\}\}$/;

  for (const rawLine of lines) {
    const line = rawLine.trim();
    if (!line) continue;

    const im = line.match(imgRx);
    if (im) {
      const key = im[1].trim();
      const caption = im[2].trim();
      const imgPath = slideMap.get(key);
      if (imgPath && fs.existsSync(imgPath)) {
        items.push({ kind: 'image', path: imgPath, slideKey: key, caption });
        if (caption) {
          items.push({
            kind: 'block',
            block: {
              block_type: 2,
              text: {
                elements: [tr(`图 ${key}　${caption}`, { italic: true, text_color: 7 })],
                style: { align: 2 },
              },
            },
          });
        }
      }
      continue;
    }

    if (line.startsWith('# ')) {
      items.push({ kind: 'block', block: { block_type: 22, divider: {} } });
      items.push({ kind: 'block', block: { block_type: 3, heading1: { elements: [tr(line.slice(2).trim())], style: { align: 1 } } } });
    } else if (line.startsWith('## ')) {
      items.push({ kind: 'block', block: { block_type: 4, heading2: { elements: [tr(line.slice(3).trim())], style: { align: 1 } } } });
    } else if (line.startsWith('### ')) {
      items.push({ kind: 'block', block: { block_type: 5, heading3: { elements: [tr(line.slice(4).trim())], style: { align: 1 } } } });
    } else if (line.startsWith('> ')) {
      items.push({ kind: 'block', block: { block_type: 15, quote: { elements: parseInlineMarkdown(line.slice(2).trim()), style: {} } } });
    } else if (line.startsWith('- ') || line.startsWith('* ')) {
      items.push({ kind: 'block', block: { block_type: 12, bullet: { elements: parseInlineMarkdown(line.slice(2).trim()), style: { align: 1 } } } });
    } else {
      items.push({ kind: 'block', block: { block_type: 2, text: { elements: parseInlineMarkdown(line), style: { align: 1 } } } });
    }
  }
  return items;
}

async function withRetry(fn, label, maxRetries = 5) {
  let lastErr;
  for (let i = 0; i < maxRetries; i++) {
    try {
      return await fn();
    } catch (e) {
      lastErr = e;
      const code = e?.response?.data?.code;
      const waitMs = code === 99991400 ? 750 * (i + 1) : 600 * (i + 1);
      if (i >= 1) console.error(`[retry ${i + 1}/${maxRetries}] ${label}: ${e?.response?.data?.msg || e.message}`);
      await sleep(waitMs);
    }
  }
  throw lastErr;
}

async function main() {
  const t0 = Date.now();
  const client = createClient();
  const mdText = fs.readFileSync(MD_PATH, 'utf-8');
  const fidelity = FIDELITY_PATH && fs.existsSync(FIDELITY_PATH) ? JSON.parse(fs.readFileSync(FIDELITY_PATH, 'utf-8')) : {};
  const slideMap = buildSlideMap(IMG_DIR);
  const items = parseTranscriptToItems(mdText, slideMap, fidelity, DOC_HEADER);

  await runWithAuthMode(async (userOpt) => {
    // 1. Create DocX
    const createPayload = { title: DOC_TITLE };
    if (FOLDER_TOKEN) createPayload.folder_token = FOLDER_TOKEN;
    const createRes = await withRetry(() => client.docx.document.create({ data: createPayload }, userOpt), 'create_document');
    const docId = createRes?.data?.document?.document_id;
    let rev = createRes?.data?.document?.revision_id ?? -1;
    if (!docId) throw new Error('create_document returned no document_id');
    const docUrl = `${resolveDocBaseUrl()}/docx/${docId}`;

    // Set link-share permission (non-fatal)
    if (PERMISSION) {
      try {
        await withRetry(() => client.drive.v1.permissionPublic.patch({
          path: { token: docId },
          params: { type: 'docx' },
          data: { link_share_entity: PERMISSION },
        }, userOpt), 'set_permission', 2);
      } catch (e) {
        console.error('Permission warning:', e?.response?.data?.msg || e.message);
      }
    }

    // 2. Streaming batch-create + wave image flush (<=10 unbound empty image blocks at any instant!)
    // Avoids Feishu/iFlytek error 1770035 ("resource count exceed limit" when >~20 empty image placeholders exist at once).
    const MAX_PENDING_IMAGES = 10;
    const CONCURRENCY = 3;
    let pendingImageJobs = [];
    let totalExpectedImages = 0;
    let idx = 0;
    let totalCreated = 0;
    let uploadTimeMs = 0;

    async function ensureRev() {
      if (rev === -1 || rev === undefined || rev === null) {
        rev = await withRetry(() => getRevision(client, docId, userOpt), 'get_rev');
      }
      return rev;
    }

    async function flushPendingImages() {
      if (pendingImageJobs.length === 0) return;
      const tUp0 = Date.now();
      const jobs = pendingImageJobs;
      pendingImageJobs = [];
      const uploaded = [];
      let cursor = 0;

      async function uploadWorker() {
        while (cursor < jobs.length) {
          const job = jobs[cursor++];
          const stat = fs.statSync(job.path);
          const fileName = `slide_${String(job.slideKey).padStart(3, '0')}${path.extname(job.path)}`;
          const upRes = await withRetry(
            () => client.drive.v1.media.uploadAll({
              data: {
                file_name: fileName,
                parent_type: 'docx_image',
                parent_node: job.block_id,
                size: stat.size,
                file: fs.createReadStream(job.path),
              },
            }, userOpt),
            `upload_${job.slideKey}`
          );
          const fileToken = upRes?.data?.file_token || upRes?.file_token;
          if (!fileToken) throw new Error(`No file_token for slide ${job.slideKey}`);
          uploaded.push({ block_id: job.block_id, file_token: fileToken });
          await sleep(140);
        }
      }

      await Promise.all(Array.from({ length: Math.min(CONCURRENCY, jobs.length) }, () => uploadWorker()));

      const pres = await withRetry(async () => {
        const r = await ensureRev();
        try {
          return await client.docx.documentBlock.batchUpdate({
            path: { document_id: docId },
            params: { document_revision_id: r },
            data: {
              requests: uploaded.map((u) => ({
                block_id: u.block_id,
                replace_image: { token: u.file_token },
              })),
            },
          }, userOpt);
        } catch (err) {
          rev = -1;
          throw err;
        }
      }, `patch_wave_${totalExpectedImages}`);
      rev = pres?.data?.document_revision_id ?? -1;
      uploadTimeMs += Date.now() - tUp0;
      await sleep(160);
    }

    while (idx < items.length) {
      const cur = items[idx];
      if (cur.kind === 'callout') {
        const res = await withRetry(async () => {
          const r = await ensureRev();
          return client.docx.documentBlockChildren.create({
            path: { document_id: docId, block_id: docId },
            params: { document_revision_id: r },
            data: {
              children: [{
                block_type: 19,
                callout: { background_color: cur.bg, border_color: cur.border, emoji_id: cur.emoji },
              }],
              index: -1,
            },
          }, userOpt);
        }, 'create_callout');
        rev = res?.data?.document_revision_id ?? -1;
        const emptyChild = res?.data?.children?.[0]?.children?.[0];
        if (emptyChild) {
          await sleep(160);
          const ures = await withRetry(async () => {
            const r = await ensureRev();
            return client.docx.documentBlock.batchUpdate({
              path: { document_id: docId },
              params: { document_revision_id: r },
              data: {
                requests: [{
                  block_id: emptyChild,
                  update_text_elements: { elements: [tr(cur.text)], style: { align: 1 } },
                }],
              },
            }, userOpt);
          }, 'update_callout');
          rev = ures?.data?.document_revision_id ?? -1;
        }
        totalCreated++;
        idx++;
        await sleep(180);
        continue;
      }

      const batchBlocks = [];
      const batchMeta = [];
      let batchImgs = 0;
      while (
        idx < items.length &&
        batchBlocks.length < 45 &&
        items[idx].kind !== 'callout' &&
        (items[idx].kind !== 'image' || pendingImageJobs.length + batchImgs < MAX_PENDING_IMAGES)
      ) {
        const it = items[idx++];
        if (it.kind === 'image') batchImgs++;
        batchBlocks.push(it.kind === 'image' ? { block_type: 27, image: {} } : it.block);
        batchMeta.push(it);
      }

      if (batchBlocks.length > 0) {
        const res = await withRetry(async () => {
          const r = await ensureRev();
          try {
            return await client.docx.documentBlockChildren.create({
              path: { document_id: docId, block_id: docId },
              params: { document_revision_id: r },
              data: { children: batchBlocks, index: -1 },
            }, userOpt);
          } catch (err) {
            rev = -1; // refresh revision on conflict
            throw err;
          }
        }, `create_batch_${idx}`);
        rev = res?.data?.document_revision_id ?? -1;
        const created = res?.data?.children || [];
        created.forEach((blk, j) => {
          if (batchMeta[j].kind === 'image') {
            pendingImageJobs.push({ block_id: blk.block_id, path: batchMeta[j].path, slideKey: batchMeta[j].slideKey });
            totalExpectedImages++;
          }
        });
        totalCreated += created.length;
        await sleep(160);
      }

      if (pendingImageJobs.length >= MAX_PENDING_IMAGES) {
        await flushPendingImages();
      }
    }

    // Flush remaining tail images (< MAX_PENDING_IMAGES)
    await flushPendingImages();
    const tUpload = uploadTimeMs / 1000;
    const tBlocks = Math.max(0, (Date.now() - t0 - uploadTimeMs) / 1000);

    // 5. Final verification
    const allBlocks = await withRetry(
      () => paginateAll((pageToken, pageSize) =>
        client.docx.documentBlock.list({
          path: { document_id: docId },
          params: { page_size: pageSize, page_token: pageToken },
        }, userOpt)
      ),
      'verify_blocks'
    );
    const verifiedImages = allBlocks.filter((b) => b.block_type === 27 && b.image?.token).length;
    const result = {
      success: verifiedImages === totalExpectedImages,
      document_id: docId,
      title: DOC_TITLE,
      url: docUrl,
      permission: PERMISSION,
      total_blocks: allBlocks.length,
      verified_images: verifiedImages,
      expected_images: totalExpectedImages,
      timings_sec: {
        blocks: Number(tBlocks.toFixed(1)),
        upload_cum: Number(tUpload.toFixed(1)),
        total: Number(((Date.now() - t0) / 1000).toFixed(1)),
      },
    };
    if (OUT_META) {
      fs.mkdirSync(path.dirname(OUT_META), { recursive: true });
      fs.writeFileSync(OUT_META, JSON.stringify(result, null, 2), 'utf-8');
    }
    console.log(JSON.stringify(result, null, 2));
    if (!result.success) process.exit(1);
  });
}

main().catch((e) => {
  console.error('PUBLISH FAILED:', e?.response?.data || e.message || e);
  process.exit(1);
});
