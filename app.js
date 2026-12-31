/* global Chart, Papa, XlsxPopulate, ExcelJS */

// ---------- Supabase data API ----------
async function getSupabaseClient() {
  await window.powerAuth.ready;
  const client = window.powerAuth.client;
  if (!client || !window.powerAuth.getUser()) throw new Error('请先登录账号');
  return client;
}

const GUEST_TEMPLATE_ID = 'guest_builtin_template';
const LOCAL_TEMPLATE_META_KEY = 'power_analysis_local_templates_v1';
function isStandaloneAdminMode() {
  return Boolean(window.powerAuth && window.powerAuth.isStandaloneAdmin && window.powerAuth.isStandaloneAdmin());
}
function isGuestMode() {
  return Boolean(window.powerAuth && (
    (window.powerAuth.isGuest && window.powerAuth.isGuest())
    || isStandaloneAdminMode()
  ));
}
function readLocalTemplateMetadata() {
  try {
    const value = JSON.parse(localStorage.getItem(LOCAL_TEMPLATE_META_KEY) || '[]');
    return Array.isArray(value) ? value : [];
  } catch {
    return [];
  }
}
function writeLocalTemplateMetadata(items) {
  localStorage.setItem(LOCAL_TEMPLATE_META_KEY, JSON.stringify(items));
}

// ---------- v74：拆解模板源数据（保存后可继续编辑） ----------
// 项目模板管理里保存的是 xlsx 快照，本身不含可编辑的通道行；
// 这里按模板 ID 另存一份源数据，供「继续编辑」还原采样通道与生成参数。
const BUILDER_SOURCE_KEY = 'builder_project_sources_v1';
const TEMPLATE_KIND_DISASSEMBLY = 'disassembly';
// v75：配置文件（QEPM conf 包）同样可以保存进项目模板管理
const TEMPLATE_KIND_CONFIG = 'config';

function readBuilderSources() {
  try {
    const value = JSON.parse(localStorage.getItem(BUILDER_SOURCE_KEY) || '{}');
    return value && typeof value === 'object' && !Array.isArray(value) ? value : {};
  } catch {
    return {};
  }
}

function writeBuilderSources(map) {
  try {
    localStorage.setItem(BUILDER_SOURCE_KEY, JSON.stringify(map || {}));
  } catch (error) { /* quota exceeded — 源数据只是编辑便利，不影响已保存模板 */ }
}

function getBuilderSource(templateId) {
  if (!templateId) return null;
  const source = readBuilderSources()[templateId];
  return source && typeof source === 'object' ? source : null;
}

function putBuilderSource(templateId, payload) {
  if (!templateId) return;
  const map = readBuilderSources();
  map[templateId] = Object.assign({}, map[templateId] || {}, payload || {});
  writeBuilderSources(map);
}

function removeBuilderSource(templateId) {
  if (!templateId) return;
  const map = readBuilderSources();
  if (!(templateId in map)) return;
  delete map[templateId];
  writeBuilderSources(map);
}

// 同一项目（rootId）下已保存的最新版本号；用于判断哪条可以作为「继续编辑」入口
function latestBuilderVersionOfRoot(rootId, sources) {
  const map = sources || readBuilderSources();
  let latest = 0;
  Object.keys(map).forEach((key) => {
    const item = map[key];
    if (!item) return;
    const root = item.rootId || key;
    if (root !== rootId) return;
    latest = Math.max(latest, Number(item.version) || 1);
  });
  return latest || 1;
}

function templateKindOf(item) {
  if (!item) return '';
  const kind = item.kind || (item.data && item.data.kind) || '';
  return kind === TEMPLATE_KIND_DISASSEMBLY || kind === TEMPLATE_KIND_CONFIG ? kind : '';
}

// ---------- v76：多个新建项目并存 ----------
// 当前项目的数据仍然存在原来那两个全局草稿 key 里（保持既有逻辑不变），
// 其余项目按 ID 存在 builder_projects_v1；切换时先快照当前项目再载入目标项目。
const BUILDER_PROJECTS_KEY = 'builder_projects_v1';

function readBuilderProjectsStore() {
  try {
    const raw = JSON.parse(localStorage.getItem(BUILDER_PROJECTS_KEY) || '{}');
    if (!raw || typeof raw !== 'object') return { activeId: '', items: {} };
    return {
      activeId: String(raw.activeId || ''),
      items: raw.items && typeof raw.items === 'object' ? raw.items : {},
    };
  } catch (error) {
    return { activeId: '', items: {} };
  }
}

function writeBuilderProjectsStore(store) {
  try {
    localStorage.setItem(BUILDER_PROJECTS_KEY, JSON.stringify(store || { activeId: '', items: {} }));
  } catch (error) { /* ignore quota */ }
}

function newBuilderProjectId() {
  return 'bp_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 6);
}

function readStoredChannelRows() {
  try {
    const value = JSON.parse(localStorage.getItem('sampling_channel_online_draft_v1') || '[]');
    return Array.isArray(value) ? value : [];
  } catch (error) { return []; }
}

function readStoredConfigOptions() {
  try {
    const value = JSON.parse(localStorage.getItem('qepm_config_gen_options_v1') || 'null');
    return value && typeof value === 'object' ? value : {};
  } catch (error) { return {}; }
}

// 把当前正在编辑的项目写回项目表（切换、新建、保存产物前调用）
// 注意：调用方必须在修改 builderProjectName / builderEditing 之前调用，
// 否则会把新项目的名称和上下文写进上一个项目。
function snapshotActiveBuilderProject() {
  const store = ensureBuilderProject();
  const activeId = store.activeId;
  if (!activeId || !store.items[activeId]) return store;
  const channels = Array.isArray(state.samplingChannelOnlineRows)
    ? state.samplingChannelOnlineRows.map((row) => Object.assign({}, row))
    : readStoredChannelRows();
  store.items[activeId] = Object.assign({}, store.items[activeId], {
    name: builderProjectName || store.items[activeId].name || '',
    channels: channels,
    config: readStoredConfigOptions(),
    editing: {
      disassembly: builderEditing ? Object.assign({}, builderEditing) : null,
      config: configBuilderEditing ? Object.assign({}, configBuilderEditing) : null,
    },
    updatedAt: Date.now(),
  });
  writeBuilderProjectsStore(store);
  return store;
}

// 取当前项目表：项目只由「命名弹窗」创建，这里不会凭空造项目。
// 有名无项目的情况下不要伪造一个「未命名项目」，否则 v72 的「首次展开先命名」
// 会被跳过，还会在项目栏里多出一条无处可删的空项目。
function ensureBuilderProject() {
  return readBuilderProjectsStore();
}

// 当前是否已经有一个真实存在的项目（决定展开时要不要先弹命名窗口）
function hasActiveBuilderProject() {
  const store = readBuilderProjectsStore();
  return Boolean(store.activeId && store.items[store.activeId]);
}

function activeBuilderProjectId() {
  const store = ensureBuilderProject();
  return store.activeId || '';
}

// 平铺顺序按「创建顺序」固定，不按最近修改排——否则切换/编辑一下标签就换位置
function builderProjectList(store) {
  const s = store || readBuilderProjectsStore();
  return Object.keys(s.items)
    .map((id) => s.items[id])
    .filter(Boolean)
    .sort((a, b) => (Number(a.createdAt) || 0) - (Number(b.createdAt) || 0));
}

function renderBuilderProjectBar() {
  const list = document.getElementById('builderProjectList');
  if (!list) return;
  const store = ensureBuilderProject();
  const items = builderProjectList(store);
  if (!items.length) {
    list.innerHTML = '<span class="builder-project-empty">未命名项目</span>';
  } else {
    // v76：平铺展示所有项目，点哪个切哪个（不再用下拉）
    list.innerHTML = items.map((item) => {
      const name = escapeHtml(item.name || '未命名项目');
      const active = item.id === store.activeId;
      return '<span class="builder-project-chip-wrap' + (active ? ' is-active' : '') + '">'
        + '<button type="button" class="builder-project-chip' + (active ? ' is-active' : '') + '"'
        + ' role="tab" aria-selected="' + (active ? 'true' : 'false') + '"'
        + ' data-project-id="' + escapeHtml(item.id) + '" title="' + name + '">'
        + '<span class="material-symbols-outlined">' + (active ? 'folder_open' : 'folder') + '</span>'
        + '<span class="builder-project-chip-name">' + name + '</span>'
        + '</button>'
        + '<button type="button" class="builder-project-chip-more" data-project-menu="' + escapeHtml(item.id) + '"'
        + ' aria-haspopup="menu" aria-label="' + name + ' 的项目操作" title="项目操作（保存 / 重命名 / 删除）">'
        + '<span class="material-symbols-outlined">more_vert</span>'
        + '</button>'
        + '</span>';
    }).join('');
  }
  const count = document.getElementById('builderProjectCount');
  if (count) count.textContent = items.length ? items.length + ' 个项目' : '';
}

// 刷新后恢复「当前项目」的身份与两类产物的编辑上下文（它们只存在项目表里）
function initActiveBuilderProject() {
  const store = readBuilderProjectsStore();
  const item = store.activeId ? store.items[store.activeId] : null;
  if (item) {
    if (!builderProjectName && item.name) builderProjectName = item.name;
    const editing = item.editing || {};
    if (!builderEditing && editing.disassembly) builderEditing = Object.assign({}, editing.disassembly);
    if (!configBuilderEditing && editing.config) configBuilderEditing = Object.assign({}, editing.config);
  }
  if (!builderProjectName) {
    try {
      const saved = String(localStorage.getItem('sampling_channel_project_name_v1') || '').trim();
      if (saved) builderProjectName = saved;
    } catch (error) { /* ignore */ }
  }
}

// 新建项目记录（数据清空由 builder-project-change 事件负责）
// 调用方必须先 snapshotActiveBuilderProject()：这里只追加新项目，不能再快照，
// 否则会把新名称 / 已清空的上下文写回上一个项目。
function registerNewBuilderProject(name) {
  const store = readBuilderProjectsStore();
  const id = newBuilderProjectId();
  store.items[id] = {
    id: id,
    name: name,
    channels: [],
    config: { project: name, platform: '', serials: {}, dab: 'spmv4' },
    editing: { disassembly: null, config: null },
    createdAt: Date.now(),
    updatedAt: Date.now(),
  };
  store.activeId = id;
  writeBuilderProjectsStore(store);
  renderBuilderProjectBar();
}

// 「继续编辑」某个已保存模板时，把它归属的项目设为当前项目（没有就补建），
// 保证后续再次保存仍落在同一个项目文件夹里
function adoptBuilderProject(projectId, name, source, artifact, editingRecord) {
  // 调用方需在改写 builderEditing/configBuilderEditing 之前完成 snapshot，
  // 这里只负责把目标项目设为当前项目并同步它的数据
  const store = readBuilderProjectsStore();
  let id = projectId || '';
  if (!id) id = newBuilderProjectId();
  const existing = store.items[id] || {
    id: id,
    createdAt: Date.now(),
    editing: { disassembly: null, config: null },
  };
  const editing = Object.assign({ disassembly: null, config: null }, existing.editing || {});
  editing[artifact] = editingRecord || null;
  // 项目名以当前项目为准，避免旧产物里的 project 字段把改名结果冲掉
  const nextConfig = Object.assign({}, (source && source.config) || {});
  if (name) nextConfig.project = name;
  store.items[id] = Object.assign({}, existing, {
    id: id,
    name: name,
    channels: (source && source.channels) || [],
    config: nextConfig,
    editing: editing,
    updatedAt: Date.now(),
  });
  store.activeId = id;
  writeBuilderProjectsStore(store);
  renderBuilderProjectBar();
  return id;
}

// 切换项目：先快照当前项目，再把目标项目写进全局草稿并重建界面
function switchBuilderProject(targetId) {
  const store = snapshotActiveBuilderProject();
  const target = store.items[targetId];
  if (!target) return;
  try {
    localStorage.setItem('sampling_channel_online_draft_v1', JSON.stringify(target.channels || []));
    localStorage.setItem('qepm_config_gen_options_v1', JSON.stringify(target.config || {}));
    localStorage.setItem('sampling_channel_project_name_v1', target.name || '');
  } catch (error) { /* ignore */ }
  store.activeId = targetId;
  writeBuilderProjectsStore(store);
  builderProjectName = target.name || builderProjectName;
  const editing = target.editing || {};
  builderEditing = editing.disassembly ? Object.assign({}, editing.disassembly) : null;
  configBuilderEditing = editing.config ? Object.assign({}, editing.config) : null;
  window.dispatchEvent(new CustomEvent('builder-project-load', {
    detail: {
      name: builderProjectName,
      channels: target.channels || [],
      config: target.config || {},
      switched: true,
    },
  }));
  renderBuilderProjectBar();
  renderAutoGenEditHint();
  renderConfigGenEditHint();
}

// ---------- v79：单个项目的保存 / 重命名 / 删除 ----------
let builderProjectMenuTarget = '';
let builderProjectRenameId = '';
let builderProjectDeleteId = '';
let builderProjectHintTimer = 0;

function setBuilderProjectHint(text) {
  const hint = document.getElementById('builderProjectHint');
  if (!hint) return;
  hint.textContent = text || '';
  hint.classList.toggle('hidden', !text);
  clearTimeout(builderProjectHintTimer);
  if (!text) return;
  builderProjectHintTimer = setTimeout(() => {
    hint.textContent = '';
    hint.classList.add('hidden');
  }, 2600);
}

function closeBuilderProjectMenu() {
  const menu = document.getElementById('builderProjectMenu');
  if (menu) menu.classList.add('hidden');
  builderProjectMenuTarget = '';
}

function openBuilderProjectMenu(trigger) {
  const menu = document.getElementById('builderProjectMenu');
  const id = trigger ? (trigger.dataset.projectMenu || '') : '';
  const bar = document.querySelector('.builder-project-bar');
  if (!menu || !bar || !id) return;
  builderProjectMenuTarget = id;
  menu.classList.remove('hidden');
  menu.style.left = '0px';
  menu.style.top = '0px';
  // 菜单是项目栏的子元素（absolute），坐标按项目栏算，
  // 这样无论面板在页面里滚到哪里、外层有没有 transform，菜单都贴着项目名弹出
  const barRect = bar.getBoundingClientRect();
  const chipRect = trigger.getBoundingClientRect();
  const width = menu.offsetWidth || 132;
  const height = menu.offsetHeight || 0;
  const maxLeft = Math.max(4, barRect.width - width - 4);
  const left = Math.max(4, Math.min(chipRect.left - barRect.left, maxLeft));
  let top = chipRect.bottom - barRect.top + 4;
  // 下方空间不够时翻到项目名上方，避免被视口底部裁掉
  const viewportRoom = (window.innerHeight || 0) - chipRect.bottom;
  if (height && viewportRoom < height + 12) {
    top = chipRect.top - barRect.top - height - 4;
  }
  menu.style.left = left + 'px';
  menu.style.top = Math.max(0, top) + 'px';
}

// 保存项目：把当前编辑中的通道 / 参数 / 版本上下文立即写回项目表
function saveBuilderProjectNow(projectId) {
  const store = readBuilderProjectsStore();
  if (!projectId || !store.items[projectId]) return;
  if (store.activeId === projectId) snapshotActiveBuilderProject();
  renderBuilderProjectBar();
  setBuilderProjectHint('已保存');
}

function openBuilderProjectRenameModal(projectId) {
  const store = readBuilderProjectsStore();
  const item = store.items[projectId];
  if (!item) return;
  builderProjectRenameId = projectId;
  const modal = document.getElementById('builderProjectRenameModal');
  const input = document.getElementById('builderProjectRenameInput');
  const error = document.getElementById('builderProjectRenameError');
  if (input) {
    input.value = item.name || '';
    input.classList.remove('is-invalid');
  }
  if (error) error.classList.add('hidden');
  if (modal) modal.classList.remove('hidden');
  setTimeout(() => {
    if (!input) return;
    input.focus({ preventScroll: true });
    input.select();
  }, 30);
}

function closeBuilderProjectRenameModal() {
  const modal = document.getElementById('builderProjectRenameModal');
  if (modal) modal.classList.add('hidden');
  builderProjectRenameId = '';
}

function renameBuilderProject(projectId, name) {
  const clean = String(name == null ? '' : name).trim();
  if (!clean) return false;
  // 改名之前先给当前项目拍快照，别把改名前的通道/编辑上下文丢掉
  if (readBuilderProjectsStore().activeId === projectId) snapshotActiveBuilderProject();
  const store = readBuilderProjectsStore();
  const item = store.items[projectId];
  if (!item) return false;
  item.name = clean;
  item.config = Object.assign({}, item.config || {}, { project: clean });
  item.updatedAt = Date.now();
  store.items[projectId] = item;
  writeBuilderProjectsStore(store);
  if (store.activeId === projectId) {
    builderProjectName = clean;
    // 当前项目改名要同步到两个生成入口的默认项目名，后续生成才用新名字
    ['autoGenProjectName', 'configGenProject'].forEach((elId) => {
      const input = document.getElementById(elId);
      if (!input) return;
      input.value = clean;
      input.dispatchEvent(new Event('input', { bubbles: true }));
    });
    try { localStorage.setItem('sampling_channel_project_name_v1', clean); } catch (error) { /* ignore */ }
  }
  renderBuilderProjectBar();
  setBuilderProjectHint('已重命名');
  // 模板库文件夹标题按当前项目名显示，改名后要重画一次
  if (Array.isArray(state.templateItems) && state.templateItems.length) renderTemplateListPage();
  return true;
}

function submitBuilderProjectRename() {
  const id = builderProjectRenameId;
  if (!id) return;
  const input = document.getElementById('builderProjectRenameInput');
  const error = document.getElementById('builderProjectRenameError');
  const clean = String((input && input.value) || '').trim();
  if (!clean) {
    if (error) error.classList.remove('hidden');
    if (input) {
      input.classList.add('is-invalid');
      input.focus({ preventScroll: true });
    }
    return;
  }
  if (renameBuilderProject(id, clean)) closeBuilderProjectRenameModal();
}

function openBuilderProjectDeleteModal(projectId) {
  const store = readBuilderProjectsStore();
  const item = store.items[projectId];
  if (!item) return;
  builderProjectDeleteId = projectId;
  const desc = document.getElementById('builderProjectDeleteDesc');
  if (desc) {
    const name = escapeHtml(item.name || '未命名项目');
    const others = builderProjectList(store).filter((one) => one.id !== projectId);
    let rest = '其他项目不受影响。';
    if (!others.length) {
      rest = '这是最后一个项目，删除后展开区会回到「未命名项目」，下次展开需要先命名。';
    } else if (store.activeId === projectId) {
      rest = '它是当前项目，删除后会自动切到「' + escapeHtml(others[0].name || '未命名项目') + '」。';
    }
    desc.innerHTML = '删除「' + name + '」？这个项目的采样通道、平台 / 卡位号与「正在编辑的版本」上下文会一起清掉，无法恢复。' + rest;
  }
  const modal = document.getElementById('builderProjectDeleteModal');
  if (modal) modal.classList.remove('hidden');
}

function closeBuilderProjectDeleteModal() {
  const modal = document.getElementById('builderProjectDeleteModal');
  if (modal) modal.classList.add('hidden');
  builderProjectDeleteId = '';
}

function deleteBuilderProject(projectId) {
  let store = readBuilderProjectsStore();
  if (!store.items[projectId]) return;
  if (store.activeId === projectId) {
    const others = builderProjectList(store).filter((item) => item.id !== projectId);
    if (others.length) {
      // 先切到别的项目（切换本身会把当前状态快照），再把这个项目删掉
      switchBuilderProject(others[0].id);
      store = readBuilderProjectsStore();
    }
  }
  delete store.items[projectId];
  if (!Object.keys(store.items).length) store.activeId = '';
  writeBuilderProjectsStore(store);
  if (!store.activeId) {
    // 一个项目都不剩：草稿、项目名、编辑上下文全部回到初始态，下次展开重新先命名
    builderProjectName = '';
    builderEditing = null;
    configBuilderEditing = null;
    window.dispatchEvent(new CustomEvent('builder-project-change', { detail: { name: '', resetChannels: true } }));
    // 事件监听会把空名称写回草稿，所以清缓存要放在派发之后
    try {
      localStorage.removeItem('sampling_channel_online_draft_v1');
      localStorage.removeItem('sampling_channel_project_name_v1');
      localStorage.removeItem('qepm_config_gen_options_v1');
    } catch (error) { /* ignore */ }
    renderAutoGenEditHint();
    renderConfigGenEditHint();
  }
  renderBuilderProjectBar();
  setBuilderProjectHint('已删除');
}

function isDisassemblyTemplate(item) {
  return templateKindOf(item) === TEMPLATE_KIND_DISASSEMBLY;
}

function isConfigTemplate(item) {
  return templateKindOf(item) === TEMPLATE_KIND_CONFIG;
}

function isBuilderTemplate(item) {
  return Boolean(templateKindOf(item));
}

// 列表分页单位：拆解模板 / 配置文件按项目聚合成一个文件夹入口，其它模板一条一个入口
function builderTemplateGroupKey(item) {
  return item.projectId || ('name:' + (item.name || ''));
}

function templateListEntryCount(items) {
  const seen = new Set();
  let count = 0;
  (items || []).forEach((item) => {
    if (!isBuilderTemplate(item)) { count += 1; return; }
    const key = builderTemplateGroupKey(item);
    if (seen.has(key)) return;
    seen.add(key);
    count += 1;
  });
  return Math.max(1, Math.ceil(count / TEMPLATE_PAGE_SIZE));
}

function templateKindLabel(item) {
  const kind = templateKindOf(item);
  if (kind === TEMPLATE_KIND_DISASSEMBLY) return '拆解模板';
  if (kind === TEMPLATE_KIND_CONFIG) return '配置文件';
  return '';
}

// ---------- v75：store-only ZIP（无第三方依赖），用于把多个 .conf + 包 JSON 存成一条模板记录 ----------
function crc32Bytes(bytes) {
  let table = crc32Bytes._table;
  if (!table) {
    table = new Uint32Array(256);
    for (let n = 0; n < 256; n += 1) {
      let c = n;
      for (let k = 0; k < 8; k += 1) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      table[n] = c >>> 0;
    }
    crc32Bytes._table = table;
  }
  let crc = 0xFFFFFFFF;
  for (let i = 0; i < bytes.length; i += 1) crc = table[(crc ^ bytes[i]) & 0xFF] ^ (crc >>> 8);
  return (crc ^ 0xFFFFFFFF) >>> 0;
}

function buildZipBlob(files) {
  const encoder = new TextEncoder();
  const entries = (files || []).map((file) => {
    const nameBytes = encoder.encode(String(file.name || 'file.txt'));
    const data = typeof file.content === 'string'
      ? encoder.encode(file.content)
      : new Uint8Array(file.content || []);
    return { nameBytes, data, crc: crc32Bytes(data) };
  });
  const now = new Date();
  const dosTime = ((now.getHours() << 11) | (now.getMinutes() << 5) | Math.floor(now.getSeconds() / 2)) & 0xFFFF;
  const dosDate = (((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate()) & 0xFFFF;
  let localSize = 0;
  let centralSize = 0;
  entries.forEach((entry) => {
    localSize += 30 + entry.nameBytes.length + entry.data.length;
    centralSize += 46 + entry.nameBytes.length;
  });
  const buffer = new Uint8Array(localSize + centralSize + 22);
  const view = new DataView(buffer.buffer);
  let offset = 0;
  const central = [];
  entries.forEach((entry) => {
    const start = offset;
    view.setUint32(offset, 0x04034b50, true); offset += 4;
    view.setUint16(offset, 20, true); offset += 2;
    view.setUint16(offset, 0x0800, true); offset += 2; // UTF-8 文件名
    view.setUint16(offset, 0, true); offset += 2;      // 存储（不压缩）
    view.setUint16(offset, dosTime, true); offset += 2;
    view.setUint16(offset, dosDate, true); offset += 2;
    view.setUint32(offset, entry.crc, true); offset += 4;
    view.setUint32(offset, entry.data.length, true); offset += 4;
    view.setUint32(offset, entry.data.length, true); offset += 4;
    view.setUint16(offset, entry.nameBytes.length, true); offset += 2;
    view.setUint16(offset, 0, true); offset += 2;
    buffer.set(entry.nameBytes, offset); offset += entry.nameBytes.length;
    buffer.set(entry.data, offset); offset += entry.data.length;
    central.push({ entry, start });
  });
  const centralStart = offset;
  central.forEach(({ entry, start }) => {
    view.setUint32(offset, 0x02014b50, true); offset += 4;
    view.setUint16(offset, 20, true); offset += 2;
    view.setUint16(offset, 20, true); offset += 2;
    view.setUint16(offset, 0x0800, true); offset += 2;
    view.setUint16(offset, 0, true); offset += 2;
    view.setUint16(offset, dosTime, true); offset += 2;
    view.setUint16(offset, dosDate, true); offset += 2;
    view.setUint32(offset, entry.crc, true); offset += 4;
    view.setUint32(offset, entry.data.length, true); offset += 4;
    view.setUint32(offset, entry.data.length, true); offset += 4;
    view.setUint16(offset, entry.nameBytes.length, true); offset += 2;
    view.setUint16(offset, 0, true); offset += 2;
    view.setUint16(offset, 0, true); offset += 2;
    view.setUint16(offset, 0, true); offset += 2;
    view.setUint16(offset, 0, true); offset += 2;
    view.setUint32(offset, 0, true); offset += 4;
    view.setUint32(offset, start, true); offset += 4;
    buffer.set(entry.nameBytes, offset); offset += entry.nameBytes.length;
  });
  const centralSizeActual = offset - centralStart;
  view.setUint32(offset, 0x06054b50, true); offset += 4;
  view.setUint16(offset, 0, true); offset += 2;
  view.setUint16(offset, 0, true); offset += 2;
  view.setUint16(offset, entries.length, true); offset += 2;
  view.setUint16(offset, entries.length, true); offset += 2;
  view.setUint32(offset, centralSizeActual, true); offset += 4;
  view.setUint32(offset, centralStart, true); offset += 4;
  view.setUint16(offset, 0, true); offset += 2;
  return new Blob([buffer], { type: 'application/zip' });
}
async function storeLocalTemplateBuffer(record, buffer) {
  await dbPut({
    id: templateCacheKey(record.id, record.version),
    templateId: record.id,
    name: record.name,
    fileName: record.fileName,
    version: record.version,
    size: buffer.byteLength,
    updatedAt: record.updatedAt,
    buffer,
  });
}
async function removeLocalTemplateBuffers(templateId) {
  const records = await dbGetAll();
  await Promise.all(records
    .filter((record) => record && record.templateId === templateId)
    .map((record) => dbDelete(record.id)));
}
function getGuestTemplateRecord() {
  return {
    id: GUEST_TEMPLATE_ID,
    name: '内置示例模板',
    project: '游客体验',
    fileName: 'template.xlsx',
    sizeBytes: 0,
    version: 1,
    createdAt: new Date(0).toISOString(),
    updatedAt: new Date(0).toISOString(),
    createdBy: 'system',
    updatedBy: 'system',
    data: {},
  };
}

function arrayBufferToBase64(buffer) {
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

function base64ToArrayBuffer(value) {
  const binary = atob(value || '');
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) bytes[i] = binary.charCodeAt(i);
  return bytes.buffer;
}

const BUILTIN_TEMPLATE_B64_URL = './template.xlsx.b64';
let builtinTemplateBufferPromise = null;

async function loadBuiltinTemplateBuffer() {
  if (!builtinTemplateBufferPromise) {
    builtinTemplateBufferPromise = (async () => {
      const response = await fetch(BUILTIN_TEMPLATE_B64_URL, { cache: 'no-cache' });
      if (!response.ok) throw new Error('内置模板加载失败');
      const base64 = (await response.text()).replace(/\s+/g, '');
      if (!base64) throw new Error('内置模板内容为空');
      return base64ToArrayBuffer(base64);
    })();
    builtinTemplateBufferPromise = builtinTemplateBufferPromise.catch((error) => {
      builtinTemplateBufferPromise = null;
      throw error;
    });
  }
  return (await builtinTemplateBufferPromise).slice(0);
}

function normalizeTemplateRow(rec) {
  const payload = rec.data || {};
  return {
    id: rec.id,
    name: rec.name,
    project: rec.project || rec.name,
    fileName: payload.file_name || `${rec.name}.xlsx`,
    sizeBytes: Number(payload.size_bytes || 0),
    version: Number(payload.version || 1),
    createdAt: rec.created_at,
    updatedAt: payload.updated_at || rec.created_at,
    createdBy: rec.user_id || '',
    updatedBy: payload.updated_by || '',
    kind: payload.kind || rec.kind || '',
    projectId: payload.project_id || rec.projectId || '',
    data: payload,
  };
}

const templateApi = {
  async list() {
    if (isStandaloneAdminMode()) {
      return readLocalTemplateMetadata().sort((a, b) => Date.parse(b.updatedAt || 0) - Date.parse(a.updatedAt || 0));
    }
    if (isGuestMode()) return [getGuestTemplateRecord()];
    const client = await getSupabaseClient();
    const { data, error } = await client.from('templates').select('*').order('created_at', { ascending: false });
    if (error) throw error;
    return (data || []).map(normalizeTemplateRow);
  },
  async get(id) {
    if (isStandaloneAdminMode()) {
      const record = readLocalTemplateMetadata().find((item) => item.id === id);
      if (!record) throw new Error('未找到本地模板');
      return record;
    }
    if (isGuestMode()) {
      if (id !== GUEST_TEMPLATE_ID) throw new Error('游客无法查看团队模板');
      return getGuestTemplateRecord();
    }
    const client = await getSupabaseClient();
    const { data, error } = await client.from('templates').select('*').eq('id', id).single();
    if (error) throw error;
    return normalizeTemplateRow(data);
  },
  async download(id) {
    if (isStandaloneAdminMode()) {
      const record = await this.get(id);
      const cached = await dbGet(templateCacheKey(record.id, record.version));
      if (!cached || !cached.buffer) throw new Error('本地模板文件不存在，请重新上传');
      return { buffer: cached.buffer, version: record.version, updatedAt: record.updatedAt, contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' };
    }
    if (isGuestMode()) {
      if (id !== GUEST_TEMPLATE_ID) throw new Error('游客无法查看团队模板');
      return { buffer: await loadBuiltinTemplateBuffer(), version: 1, updatedAt: null, contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' };
    }
    const record = await this.get(id);
    const base64 = record.data && record.data.base64;
    if (!base64) throw new Error('模板文件内容为空');
    return { buffer: base64ToArrayBuffer(base64), version: record.version, updatedAt: record.updatedAt, contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' };
  },
  async upload({ file, name, fileName, version, kind, projectId }) {
    if (!window.powerAuth.isAdmin()) throw new Error('只有管理员可以上传模板');
    // v74：拆解模板保存时可按项目版本号写入，并带上类型标记
    const nextVersion = Number(version) > 0 ? Math.floor(Number(version)) : 1;
    const nextKind = kind || '';
    const nextProjectId = projectId || '';
    if (isStandaloneAdminMode()) {
      const buffer = await file.arrayBuffer();
      const now = new Date().toISOString();
      const record = {
        id: `local_${crypto.randomUUID()}`,
        name,
        project: name,
        fileName: fileName || file.name,
        sizeBytes: buffer.byteLength,
        version: nextVersion,
        kind: nextKind,
        projectId: nextProjectId,
        createdAt: now,
        updatedAt: now,
        createdBy: 'standalone-admin',
        updatedBy: 'standalone-admin',
        data: nextKind ? { kind: nextKind, project_id: nextProjectId } : {},
      };
      await storeLocalTemplateBuffer(record, buffer);
      writeLocalTemplateMetadata([record, ...readLocalTemplateMetadata()]);
      return record;
    }
    const client = await getSupabaseClient();
    const user = window.powerAuth.getUser();
    const buffer = await file.arrayBuffer();
    const payload = { base64: arrayBufferToBase64(buffer), file_name: fileName || file.name, size_bytes: buffer.byteLength, version: nextVersion, updated_at: new Date().toISOString(), updated_by: user.email };
    if (nextKind) payload.kind = nextKind;
    if (nextProjectId) payload.project_id = nextProjectId;
    const { data, error } = await client.from('templates').insert({ user_id: user.id, name, project: name, data: payload }).select().single();
    if (error) throw error;
    return normalizeTemplateRow(data);
  },
  async update(id, { file, name, fileName } = {}) {
    if (!window.powerAuth.isAdmin()) throw new Error('只有管理员可以修改模板');
    if (isStandaloneAdminMode()) {
      const items = readLocalTemplateMetadata();
      const index = items.findIndex((item) => item.id === id);
      if (index < 0) throw new Error('未找到本地模板');
      const current = items[index];
      const now = new Date().toISOString();
      const nextVersion = file ? Number(current.version || 1) + 1 : Number(current.version || 1);
      const nextRecord = {
        ...current,
        name: name !== undefined && name !== null ? name : current.name,
        project: name !== undefined && name !== null ? name : (current.project || current.name),
        fileName: fileName || (file && file.name) || current.fileName,
        version: nextVersion,
        updatedAt: now,
        updatedBy: 'standalone-admin',
      };
      if (file) {
        const buffer = await file.arrayBuffer();
        nextRecord.sizeBytes = buffer.byteLength;
        await storeLocalTemplateBuffer(nextRecord, buffer);
        await pruneStaleBlobCacheForTemplate(id, nextVersion);
      }
      items[index] = nextRecord;
      writeLocalTemplateMetadata(items);
      return nextRecord;
    }
    const client = await getSupabaseClient();
    const current = await this.get(id);
    const payload = { ...(current.data || {}) };
    if (file) {
      const buffer = await file.arrayBuffer();
      payload.base64 = arrayBufferToBase64(buffer);
      payload.size_bytes = buffer.byteLength;
      payload.file_name = fileName || file.name;
      payload.version = Number(payload.version || 1) + 1;
    }
    payload.updated_at = new Date().toISOString();
    payload.updated_by = window.powerAuth.getUser().email;
    const changes = { data: payload };
    if (name !== undefined && name !== null) {
      changes.name = name;
      changes.project = name;
    }
    const { data, error } = await client.from('templates').update(changes).eq('id', id).select().single();
    if (error) throw error;
    return normalizeTemplateRow(data);
  },
  async remove(id) {
    if (!window.powerAuth.isAdmin()) throw new Error('只有管理员可以删除模板');
    if (isStandaloneAdminMode()) {
      const items = readLocalTemplateMetadata();
      if (!items.some((item) => item.id === id)) throw new Error('未找到本地模板');
      writeLocalTemplateMetadata(items.filter((item) => item.id !== id));
      await removeLocalTemplateBuffers(id);
      return { ok: true };
    }
    const client = await getSupabaseClient();
    const { error } = await client.from('templates').delete().eq('id', id);
    if (error) throw error;
    return { ok: true };
  },
};

function clearTransientCaches() {
  try {
    const HISTORY_KEY = 'qepm_operation_history';
    const DEFAULT_COLUMNS_KEY = 'qepm_default_columns';
    // 这些是用户数据（草稿 / 自定义配置 / 器件功耗库），必须跨刷新保留，
    // 不能被“清理临时缓存”误删。
    const keepKeys = new Set([
      HISTORY_KEY,
      DEFAULT_COLUMNS_KEY,
      'sampling_channel_online_draft_v1',
      'sampling_channel_rules_v1',
      'sampling_channel_columns_v1',
      'device_power_db_menu_v1',
      'device_power_db_data_v1',
      // 配置文件生成的四项参数（项目名 / 采集卡位号 / 平台 / DAB），刷新后要能复现
      'qepm_config_gen_options_v1',
      // v74：拆解模板的可编辑源数据（保存到项目模板管理后可继续编辑），属于用户数据
      'builder_project_sources_v1',
      // v76：多个新建项目的项目表 + 当前项目名，刷新后必须还在，否则项目会丢
      'builder_projects_v1',
      'sampling_channel_project_name_v1',
      // 续航/功耗现状：项目、电池参数、场景电流台账与 DOU 续航模型
      'endurance_status_v1',
      // 续航 DOU 网格布局偏好（自定义列宽 / 行高），刷新后需保留
      'endurance_grid_layout_v1',
      // v82：独立管理员的模板库元信息（文件本体在 IndexedDB），
      // 清掉它会让刷新后的模板列表变空、文件变成取不到记录的孤儿
      LOCAL_TEMPLATE_META_KEY,
      // 侧栏导航（v89）：上次停留的功能页 + 功耗拆解分析分组的折叠偏好，刷新后要还原
      'power_analysis_last_feature_page_v1',
      'power_analysis_sidebar_group_collapsed_v1',
      // 侧栏器件分类树（v20261230f）：器件库分组折叠 + 一级分类折叠 + 上次查看的二级分类
      'power_analysis_db_group_collapsed_v1',
      'device_power_db_collapsed_v1',
      'power_analysis_last_dpdb_category_v1',
      // 云文档导入（v20261231c）：飞书用户授权令牌（access_token / refresh_token），清理缓存不能把登录态清掉
      'power_analysis_feishu_oauth_v1',
    ]);
    const keepValues = {};
    keepKeys.forEach((key) => {
      const value = localStorage.getItem(key);
      if (value !== null) keepValues[key] = value;
    });
    // Supabase 登录态默认存在 localStorage 的 sb-<ref>-auth-token（分片时为
    // .0/.1…，PKCE 还会写 sb-<ref>-auth-token-code-verifier）。这些不是临时缓存，
    // 清掉会让已登录用户刷新后变成未登录，必须一并保留。
    const isAuthStorageKey = (key) => !!key && (
      /^sb-.*-auth-token(\.\d+)?$/i.test(key)
      || /^sb-.*-auth-token-code-verifier$/i.test(key)
      || key === 'supabase.auth.token'
    );
    const removeKeys = [];
    for (let i = 0; i < localStorage.length; i++) {
      const key = localStorage.key(i);
      if (!key) continue;
      if (keepKeys.has(key)) continue;
      if (isAuthStorageKey(key)) {
        keepKeys.add(key);
        const value = localStorage.getItem(key);
        if (value !== null) keepValues[key] = value;
        continue;
      }
      removeKeys.push(key);
    }
    removeKeys.forEach((key) => localStorage.removeItem(key));
    Object.keys(keepValues).forEach((key) => localStorage.setItem(key, keepValues[key]));
    const standaloneAdminSession = sessionStorage.getItem('power_analysis_standalone_admin');
    // 飞书授权跳转期间（回调页刚加载）必须保留 OAuth state，否则回调校验会失败
    const feishuOAuthPending = sessionStorage.getItem('power_analysis_feishu_oauth_pending_v1');
    sessionStorage.clear();
    if (standaloneAdminSession) sessionStorage.setItem('power_analysis_standalone_admin', standaloneAdminSession);
    if (feishuOAuthPending) sessionStorage.setItem('power_analysis_feishu_oauth_pending_v1', feishuOAuthPending);
    // 保留 IndexedDB 模板库 qepm_template_store 与历史缓存 qepm_history_store：
    // 模板与历史结果都需要跨刷新保留，避免模板丢失或历史回溯能力失效。
    if (typeof window !== 'undefined' && window.__QEP_APP_READY__ && typeof resetWorkspaceState === 'function') {
      resetWorkspaceState();
    }
  } catch (e) {
    console.warn('clearTransientCaches failed', e);
  }
}
clearTransientCaches();

const TARGET_SHEET_NAME = '6-QEPM原始数据';
const PREVIEW_SHEET_NAME = '3_功耗采集数据表';
const TEMPLATE_BUILDER_STORAGE_KEY = 'qepm_template_builder_draft_v1';
const TEMPLATE_BUILDER_COLUMN_COUNT = 13;
const TEMPLATE_BUILDER_START_ROW = 2;
const TEMPLATE_BUILDER_END_ROW = 138;
const TEMPLATE_BUILDER_MAX_ROWS = 300;
const DB_NAME = 'qepm_template_store';
const DB_VERSION = 2;
const STORE_NAME = 'templates';
const HISTORY_STORE_NAME = 'qepm_history_store';
const WRITE_BATCH_SIZE = 2000;
const UI_YIELD_EVERY_BATCHES = 2;

// Strictly matches a pure numeric string (optional sign, integer/decimal, scientific notation).
const NUMERIC_RE = /^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/;

// ---- 预览结果列配置 ----
// 预览需要展示「CSV 写入模板后」的处理结果值；但导出的 workbook 仍要保留模板公式。
// xlsx-populate 读取公式格时拿到的是模板缓存值，所以这里保留一层“仅预览使用”的 JS 侧结果覆盖，
// 不回写 workbook，只用于 render preview。
// 说明：6-QEPM原始数据 的表头位于第 3 行（csvRows 下标 2），数据从第 5 行（下标 4）开始，
// 对应模板里 5-测试原始数据 的 AVERAGE / HLOOKUP 公式结构。
const QEPM_HEADER_ROW_INDEX = 2;
const QEPM_DATA_START_INDEX = 4;

// 「3_功耗采集数据表」常见列位（1 基）。真实模板列位仍会在运行时按公式动态识别。
const COL_L_CHANNEL = 12;         // fallback: 采样通道编号（QEPM）
const COL_M_VAVG = 13;            // fallback: Vavg(V)
const COL_N_IAVG = 14;            // fallback: Iavg(mA)
const COL_O_PAVG = 15;            // fallback: Pavg(mW)
const COL_P_DCDC_NAME = 16;       // fallback: DCDC
const COL_Q_DCDC_EFF = 17;        // fallback: DCDC Efficiency
const COL_R_LDO_NAME = 18;        // fallback: LDO
const COL_S_LDO_EFF = 19;         // fallback: LDO Efficiency
const COL_T_TOTAL_EFF = 20;       // fallback: Total Efficiency
const COL_U_PWR_VBATT = 21;       // fallback: Power @VBATT
const COL_V_INCLUDE_SUM = 22;     // fallback: Include in Sum?
const COL_W_POWER_IN_SUM = 23;    // fallback: Power in Sum

// Admin identity is controlled by POWER_ANALYSIS_CONFIG.adminEmails.
const ADMIN_STORAGE_KEY = 'qepm_admin_session';
const DEFAULT_COLUMNS_STORAGE_KEY = 'qepm_default_columns';
const FALLBACK_DEFAULT_COLUMNS = 'A-D,L-O';

// Target header keywords for auto-detecting default display columns
const AUTO_DETECT_HEADERS = [
  { keywords: ['模块'], exclude: ['子模块', 'tiny', '小模块'] },
  { keywords: ['子模块'] },
  { keywords: ['tiny模块', 'tiny'] },
  { keywords: ['power domain', 'power_domain', 'powerdomain'] },
  { keywords: ['采样通道编号', 'QEPM', '通道编号'], exclude: [] },
  { keywords: ['Vavg', 'V_avg', 'V avg', 'Vavg(V)'] },
  { keywords: ['Iavg', 'I_avg', 'I avg', 'Iavg(mA)'] },
  { keywords: ['Pavg', 'P_avg', 'P avg', 'Pavg(mW)'] },
];

// Column header keywords that identify "采样结果" value columns (should not be truncated)
const VALUE_COL_KEYWORDS = ['vavg', 'iavg', 'pavg', 'v_avg', 'i_avg', 'p_avg'];

// Operation history
const HISTORY_STORAGE_KEY = 'qepm_operation_history';
const HISTORY_MAX = 200;
const HISTORY_CACHE_MAX = 50;
const HISTORY_CSV_CACHE_LIMIT_BYTES = 20 * 1024 * 1024;
const HISTORY_CSV_ROW_SOFT_LIMIT = 5000;

// Chart plotting cap (avoid too many points causing lag)
const CHART_MAX_POINTS = 1500;

// Waveform metric types (for channel click → chart)
const METRIC_CURRENT  = 'current';
const METRIC_VOLTAGE  = 'voltage';
const METRIC_POWER    = 'power';
const METRIC_LABELS   = { [METRIC_CURRENT]: '电流 (I)', [METRIC_VOLTAGE]: '电压 (V)', [METRIC_POWER]: '功率 (P)' };
const METRIC_UNITS    = { [METRIC_CURRENT]: 'mA', [METRIC_VOLTAGE]: 'V', [METRIC_POWER]: 'mW' };
const METRIC_REGEX    = {
  [METRIC_CURRENT]: /(_i$|_i_|_curr|current|电流|iavg|\(ma\)|_ma$)/i,
  [METRIC_VOLTAGE]: /(_v$|_v_|_volt|voltage|电压|vavg|\(v\)|_vbat)/i,
  [METRIC_POWER]:   /(_p$|_pwr|power|功率|pavg|\(mw\))/i,
};

// Template pagination
const TEMPLATE_PAGE_SIZE = 5;

// Compare snapshots
const COMPARE_MAX = 10;

// Batch upload caps
const BATCH_MAX = 8;
const DATA_EXPORT_MAX_FILES = 50;

// Compare column semantics for the 功耗采集数据表 (0-based sheet column indices):
//  - columns [0, 13)  => A..M common headers (M = 采样通道编号 QEPM)
//  - columns 13,14,15 => N / O / P value columns (P = Pavg(mW) = Power)
const COMPARE_COMMON_END = 13;      // columns < 13 are common titles
const COMPARE_VALUE_COLS = [13, 14, 15]; // N, O, P
const CHANNEL_COL = 12;             // M column, QEPM 采样通道编号 (fallback)
const POWER_COL_DEFAULT = 15;       // P column, Pavg(mW)

// Palette for datasets / compare groups
const DS_COLORS = ['#4f46e5', '#ec4899', '#0ea5e9', '#f59e0b', '#10b981', '#ef4444'];

const state = {
  // ---- Datasets (batch upload) ----
  // each: { id, fileName, csvRows, csvHeaderRowIndex, csvDataStartRow,
  //         processedRows, processedMerges, workbookBlob, projectId, projectName }
  datasets: [],
  activeDatasetId: null,

  // ---- Active-dataset mirrors (kept in sync for legacy code paths) ----
  csvRows: [],
  processedRows: [],
  processedMerges: [],
  fileName: '',
  workbookBlob: null,

  activeProject: null,
  isAdmin: false,
  // v76：项目模板管理里按项目分组的文件夹折叠状态 { [groupKey]: true }
  templateGroupCollapsed: {},

  // CSV column-search & chart states
  csvSearchKeyword: '',
  csvSearchMode: 'manual', // manual | channel
  csvMatchedCols: [],
  csvChartSelectedCols: [],
  csvHeaderRowIndex: -1,
  csvDataStartRow: -1,

  // Processed preview column filter (0-based)
  processedColIndices: null,

  // Compare common-column selections (0-based, < COMPARE_COMMON_END).
  // Global default for all projects when no per-project override.
  // null = default: show QEPM + Vavg (auto-detected per snapshot).
  compareCommonColIndices: null,
  // Per-project overrides: { [projectId]: number[] | null }.
  // When a project entry is:
  //   - an array: use that explicit common-column list for snapshots of the project
  //   - null: force the project back to default behaviour (global setting or QEPM+Vavg)
  //   - missing: fall back to the global compareCommonColIndices, then QEPM+Vavg
  compareCommonColIndicesByProject: {},

  // Cross-project custom channel selection: { [groupId]: { [projectKey]: { snapId, channel, colIndex } } }
  crossProjectChannelSelection: {},
  crossProjectChartInstances: {},

  // Chart instance
  chartInstance: null,
  // Template rename modal context
  templateRenameContext: null,
  // Waveform metric selection (channel click chart)
  channelMetricType: METRIC_CURRENT, // default: show current
  channelMetricCols: { [METRIC_CURRENT]: [], [METRIC_VOLTAGE]: [], [METRIC_POWER]: [] },
  channelAllMatchedCols: [], // all matched columns for the clicked channel
  // Cross-project waveform metric type (per group)
  crossProjectMetricType: {}, // { [groupId]: METRIC_CURRENT | METRIC_VOLTAGE | METRIC_POWER }

  // Template management views + pagination
  templateItems: [],
  templateView: 'list',
  templateDetailId: null,
  templatePage: 1,
  // Whether the current signed-in user is an admin according to the backend.
  // The local admin toggle (state.isAdmin) still controls UI visibility, but
  // any write operation ultimately depends on the backend accepting the call.
  serverIsAdmin: false,
  serverUser: null,
  templatesLoadError: null,
  historyItems: [],

  // Browser-side data breakdown template builder
  templateBuilder: {
    projectName: '',
    rows: [],
    ready: false,
    saveTimer: null,
  },

  // Independent data-export workflow
  dataExport: {
    templateId: '',
    files: [],
    activePreviewId: null,
    destination: 'local',
    directoryHandle: null,
  },

  // Sampling channel online form data
  samplingChannelOnlineRows: [],

  // Compare groups (in-memory). Each group is an independent comparison table.
  // { id, name, snapshots: [], highlightDiff: false }
  compareGroups: [{ id: 'grp_init', name: '对比组 1', snapshots: [], highlightDiff: false }],

  // Multi-project split preview: track active dataset per project column
  // { [projectId]: datasetId }
  projectActiveDsIds: {},

  // Self-select preview: dataset ids explicitly HIDDEN from the result preview.
  // Empty set = show all. Using a "hidden" set means newly exported datasets
  // are shown by default.
  previewHiddenIds: new Set(),
};

const els = {
  templateInput: document.getElementById('templateInput'),
  fileInput: document.getElementById('fileInput'),
  fileInputNew: document.getElementById('fileInputNew'),
  projectNameInput: document.getElementById('projectNameInput'),
  projectSelect: document.getElementById('projectSelect'),
  projectSelectHint: document.getElementById('projectSelectHint'),
  downloadTemplateBtn: document.getElementById('downloadTemplateBtn'),
  builtinTemplateDownloadLink: document.getElementById('builtinTemplateDownloadLink'),
  mainStatus: document.getElementById('mainStatus'),
  activeTemplateChip: document.getElementById('activeTemplateChip'),
  activeProject: document.getElementById('activeProject'),
  fileName: document.getElementById('fileName'),
  exportBtn: document.getElementById('exportBtn'),
  previewBtn: document.getElementById('previewBtn'),
  downloadBtn: document.getElementById('downloadBtn'),
  downloadAllBtn: document.getElementById('downloadAllBtn'),
  resultActions: document.getElementById('resultActions'),
  downloadTip: document.getElementById('downloadTip'),
  tableHead: document.getElementById('tableHead'),
  tableBody: document.getElementById('tableBody'),
  processedHead: document.getElementById('processedHead'),
  processedBody: document.getElementById('processedBody'),
  processedSingleWrap: document.getElementById('processedSingleWrap'),
  processedSplitContainer: document.getElementById('processedSplitContainer'),
  datasetSelectPanel: document.getElementById('datasetSelectPanel'),
  processedMatchBanner: document.getElementById('processedMatchBanner'),
  processedSection: document.getElementById('processedSection'),
  csvPreviewSection: document.getElementById('csvPreviewSection'),
  previewStatus: document.getElementById('previewStatus'),
  processedStatus: document.getElementById('processedStatus'),
  datasetTabs: document.getElementById('datasetTabs'),
  templateList: document.getElementById('templateList'),
  templateListView: document.getElementById('templateListView'),
  templateDetailView: document.getElementById('templateDetailView'),
  templateDetailBack: document.getElementById('templateDetailBack'),
  templateDetailBody: document.getElementById('templateDetailBody'),
  templateUploadView: document.getElementById('templateUploadView'),
  templateUploadBack: document.getElementById('templateUploadBack'),
  templateNewBtn: document.getElementById('templateNewBtn'),
  templatePaginationBar: document.getElementById('templatePaginationBar'),
  templatePageInfo: document.getElementById('templatePageInfo'),
  templatePrevBtn: document.getElementById('templatePrevBtn'),
  templateNextBtn: document.getElementById('templateNextBtn'),
  // Template builder
  templateBuilderDisclosure: document.getElementById('templateBuilderDisclosure'),
  samplingChannelLocalFile: document.getElementById('samplingChannelLocalFile'),
  samplingChannelLocalFileName: document.getElementById('samplingChannelLocalFileName'),
  // Device power database
  dpdbMenu: document.getElementById('dpdbMenu'),
  dpdbAddCategoryBtn: document.getElementById('dpdbAddCategoryBtn'),
  dpdbUploadBtn: document.getElementById('dpdbUploadBtn'),
  dpdbFileInput: document.getElementById('dpdbFileInput'),
  dpdbContentTitle: document.getElementById('dpdbContentTitle'),
  dpdbContentMeta: document.getElementById('dpdbContentMeta'),
  samplingChannelOnlineToggle: document.getElementById('samplingChannelOnlineToggle'),
  samplingChannelOnlineForm: document.getElementById('samplingChannelOnlineForm'),
  samplingChannelOnlineAddRow: document.getElementById('samplingChannelOnlineAddRow'),
  samplingChannelOnlineExportCSV: document.getElementById('samplingChannelOnlineExportCSV'),
  samplingChannelOnlineClear: document.getElementById('samplingChannelOnlineClear'),
  samplingChannelOnlineBody: document.getElementById('samplingChannelOnlineBody'),
  samplingChannelOnlineEmpty: document.getElementById('samplingChannelOnlineEmpty'),
  samplingChannelOnlineRowCount: document.getElementById('samplingChannelOnlineRowCount'),
  samplingChannelOnlineTableWrap: document.getElementById('samplingChannelOnlineTableWrap'),
  templateBuilderProjectName: document.getElementById('templateBuilderProjectName'),
  templateBuilderStatus: document.getElementById('templateBuilderStatus'),
  templateBuilderHead: document.getElementById('templateBuilderHead'),
  templateBuilderBody: document.getElementById('templateBuilderBody'),
  templateBuilderSummary: document.getElementById('templateBuilderSummary'),
  templateBuilderAddRow: document.getElementById('templateBuilderAddRow'),
  templateBuilderReset: document.getElementById('templateBuilderReset'),
  templateBuilderExport: document.getElementById('templateBuilderExport'),
  // Admin
  adminModal: document.getElementById('adminModal'),
  templateRenameModal: document.getElementById('templateRenameModal'),
  templateRenameInput: document.getElementById('templateRenameInput'),
  templateRenameDesc: document.getElementById('templateRenameDesc'),
  templateRenameError: document.getElementById('templateRenameError'),
  templateRenameConfirmBtn: document.getElementById('templateRenameConfirmBtn'),
  templateRenameCancelBtn: document.getElementById('templateRenameCancelBtn'),
  adminPasswordInput: document.getElementById('adminPasswordInput'),
  adminLoginError: document.getElementById('adminLoginError'),
  adminLoginBtn: document.getElementById('adminLoginBtn'),
  adminCancelBtn: document.getElementById('adminCancelBtn'),
  adminBadge: document.getElementById('adminBadge'),
  adminToggleBtn: document.getElementById('adminToggleBtn'),
  // History
  historyList: document.getElementById('historyList'),
  clearHistoryBtn: document.getElementById('clearHistoryBtn'),
  clearHistoryCacheBtn: document.getElementById('clearHistoryCacheBtn'),
  // CSV upload display
  csvUploadArea: document.getElementById('csvUploadArea'),
  csvDropzone: document.getElementById('csvDropzone'),
  csvFileInfo: document.getElementById('csvFileInfo'),
  csvFileNameDisplay: document.getElementById('csvFileNameDisplay'),
  csvFileMetaDisplay: document.getElementById('csvFileMetaDisplay'),
  reuploadCsvBtn: document.getElementById('reuploadCsvBtn'),
  // CSV controls
  csvColSearch: document.getElementById('csvColSearch'),
  csvColSearchBtn: document.getElementById('csvColSearchBtn'),
  csvColResetBtn: document.getElementById('csvColResetBtn'),
  csvMatchInfo: document.getElementById('csvMatchInfo'),
  csvColPickerWrap: document.getElementById('csvColPickerWrap'),
  csvColCheckList: document.getElementById('csvColCheckList'),
  chartType: document.getElementById('chartType'),
  generateChartBtn: document.getElementById('generateChartBtn'),
  clearChartBtn: document.getElementById('clearChartBtn'),
  chartContainer: document.getElementById('chartContainer'),
  chartTitle: document.getElementById('chartTitle'),
  chartMeta: document.getElementById('chartMeta'),
  chartResetBtn: document.getElementById('chartResetBtn'),
  csvChart: document.getElementById('csvChart'),
  chartMetricSelector: document.getElementById('chartMetricSelector'),
  // Processed controls
  processedColRange: document.getElementById('processedColRange'),
  processedApplyFilter: document.getElementById('processedApplyFilter'),
  processedShowAllBtn: document.getElementById('processedShowAllBtn'),
  processedRestoreDefaultBtn: document.getElementById('processedRestoreDefaultBtn'),
  processedSetDefaultBtn: document.getElementById('processedSetDefaultBtn'),
  processedAddCompareBtn: document.getElementById('processedAddCompareBtn'),
  compareAllBtn: document.getElementById('compareAllBtn'),
  // Compare
  compareArea: document.getElementById('compareArea'),
  compareGroupsContainer: document.getElementById('compareGroupsContainer'),
  compareGroupsChip: document.getElementById('compareGroupsChip'),
  addCompareGroupBtn: document.getElementById('addCompareGroupBtn'),
  // Independent data export
  dataExportTemplateSelect: document.getElementById('dataExportTemplateSelect'),
  dataExportTemplateHint: document.getElementById('dataExportTemplateHint'),
  dataExportTemplateStatus: document.getElementById('dataExportTemplateStatus'),
  dataExportFileInput: document.getElementById('dataExportFileInput'),
  dataExportDropzone: document.getElementById('dataExportDropzone'),
  dataExportFileList: document.getElementById('dataExportFileList'),
  dataExportReimportBtn: document.getElementById('dataExportReimportBtn'),
  dataExportImportStatus: document.getElementById('dataExportImportStatus'),
  dataExportPreviewBtn: document.getElementById('dataExportPreviewBtn'),
  dataExportPreviewStatus: document.getElementById('dataExportPreviewStatus'),
  dataExportPreviewTabs: document.getElementById('dataExportPreviewTabs'),
  dataExportPreviewPanel: document.getElementById('dataExportPreviewPanel'),
  dataExportPreviewMeta: document.getElementById('dataExportPreviewMeta'),
  dataExportPreviewHead: document.getElementById('dataExportPreviewHead'),
  dataExportPreviewBody: document.getElementById('dataExportPreviewBody'),
  dataExportPreviewTip: document.getElementById('dataExportPreviewTip'),
  dataExportRunStatus: document.getElementById('dataExportRunStatus'),
  dataExportResultActions: document.getElementById('dataExportResultActions'),
  dataExportTip: document.getElementById('dataExportTip'),
  dataExportDestinationRadios: document.querySelectorAll('input[name="dataExportDestination"]'),
  dataExportLocalPanel: document.getElementById('dataExportLocalPanel'),
  dataExportCloudNewPanel: document.getElementById('dataExportCloudNewPanel'),
  dataExportCloudExistingPanel: document.getElementById('dataExportCloudExistingPanel'),
  dataExportLocalName: document.getElementById('dataExportLocalName'),
  dataExportChooseFolderBtn: document.getElementById('dataExportChooseFolderBtn'),
  dataExportFolderName: document.getElementById('dataExportFolderName'),
  dataExportLocalSaveBtn: document.getElementById('dataExportLocalSaveBtn'),
  dataExportCloudName: document.getElementById('dataExportCloudName'),
  dataExportCloudFolder: document.getElementById('dataExportCloudFolder'),
  dataExportCloudNewSource: document.getElementById('dataExportCloudNewSource'),
  dataExportCloudCreateBtn: document.getElementById('dataExportCloudCreateBtn'),
  dataExportCloudUrl: document.getElementById('dataExportCloudUrl'),
  dataExportCloudExistingSource: document.getElementById('dataExportCloudExistingSource'),
  dataExportCloudSheetMode: document.getElementById('dataExportCloudSheetMode'),
  dataExportCloudSheetNameLabel: document.getElementById('dataExportCloudSheetNameLabel'),
  dataExportCloudSheetName: document.getElementById('dataExportCloudSheetName'),
  dataExportCloudStartCellField: document.getElementById('dataExportCloudStartCellField'),
  dataExportCloudStartCell: document.getElementById('dataExportCloudStartCell'),
  dataExportCloudWriteBtn: document.getElementById('dataExportCloudWriteBtn'),
  dataExportDestinationStatus: document.getElementById('dataExportDestinationStatus'),
  // Header tooltip
  headerTooltip: document.getElementById('headerTooltip'),
};

function syncPreviewSectionVisibility() {
  const hasCsv = state.csvRows.length > 0;
  const hasProcessed = state.processedRows.length > 0;
  const hasCompare = state.datasets.some((d) => d.processedRows && d.processedRows.length)
    || state.compareGroups.some((g) => g.snapshots.length > 0);
  const showDatasetTabs = state.datasets.length > 1;

  if (els.csvPreviewSection) els.csvPreviewSection.classList.toggle('hidden', !hasCsv);
  if (els.processedSection) els.processedSection.classList.toggle('hidden', !hasProcessed);
  if (els.compareArea) els.compareArea.classList.toggle('hidden', !hasCompare);
  if (els.datasetTabs) els.datasetTabs.classList.toggle('hidden', !showDatasetTabs);
}

function resetWorkspaceState() {
  clearChart();
  state.datasets = [];
  state.activeDatasetId = null;
  state.csvRows = [];
  state.processedRows = [];
  state.processedMerges = [];
  state.fileName = '';
  state.workbookBlob = null;
  state.activeProject = null;
  state.csvSearchKeyword = '';
  state.csvSearchMode = 'manual';
  state.csvMatchedCols = [];
  state.csvChartSelectedCols = [];
  state.csvHeaderRowIndex = -1;
  state.csvDataStartRow = -1;
  state.processedColIndices = null;
  state.compareCommonColIndices = null;
  state.compareCommonColIndicesByProject = {};
  Object.values(state.crossProjectChartInstances || {}).forEach((chart) => { try { chart.destroy(); } catch (e) { /* noop */ } });
  state.crossProjectChannelSelection = {};
  state.crossProjectChartInstances = {};
  resetCompareGroups();

  if (els.tableHead) els.tableHead.innerHTML = '';
  if (els.tableBody) els.tableBody.innerHTML = '';
  if (els.processedHead) els.processedHead.innerHTML = '';
  if (els.processedBody) els.processedBody.innerHTML = '';
  if (els.compareGroupsContainer) els.compareGroupsContainer.innerHTML = '';
  if (els.compareGroupsChip) els.compareGroupsChip.textContent = '';
  if (els.datasetTabs) els.datasetTabs.innerHTML = '';
  if (els.previewStatus) els.previewStatus.textContent = '暂无数据';
  if (els.processedStatus) els.processedStatus.textContent = '尚未生成';
  if (els.fileName) els.fileName.textContent = '未上传';
  if (els.activeProject) els.activeProject.textContent = '未选择';
  if (els.mainStatus) els.mainStatus.textContent = '未选模板';
  if (els.chartTitle) els.chartTitle.textContent = '数据图表';
  if (els.chartMeta) els.chartMeta.textContent = '';
  if (els.csvFileNameDisplay) els.csvFileNameDisplay.textContent = '未上传';
  if (els.csvFileMetaDisplay) els.csvFileMetaDisplay.textContent = '等待上传';
  if (els.csvColSearch) els.csvColSearch.value = '';
  if (els.csvColCheckList) els.csvColCheckList.innerHTML = '';
  if (els.csvColPickerWrap) els.csvColPickerWrap.classList.add('hidden');
  if (els.processedColRange) els.processedColRange.value = getDefaultProcessedColumns();
  if (els.fileInput) els.fileInput.value = '';
  if (els.fileInputNew) els.fileInputNew.value = '';

  renderPreview();
  updateMatchInfoAndPicker();
  updateCsvFileDisplay();
  updateSummary();
  syncPreviewSectionVisibility();
}

function getDefaultProcessedColumns() {
  const saved = localStorage.getItem(DEFAULT_COLUMNS_STORAGE_KEY);
  // 兼容旧版本默认值：之前误设为 A-D,M-P，这里迁移到用户最新要求的 A-D,L-O
  if (!saved || !saved.trim()) return FALLBACK_DEFAULT_COLUMNS;
  const trimmed = saved.trim();
  return trimmed === 'A-D,M-P' ? FALLBACK_DEFAULT_COLUMNS : trimmed;
}

function applyProcessedColumnExpression(expression) {
  state.processedColIndices = parseColRange(expression);
  renderProcessedPreview();
}

function restoreDefaultProcessedColumns() {
  // Prefer auto-detection from current data; fall back to saved/FALLBACK
  let defaultColumns = getDefaultProcessedColumns();
  const autoDetected = autoDetectDefaultColumns(state.processedRows);
  if (autoDetected && autoDetected.length) {
    defaultColumns = autoDetected.map((i) => indexToColLetter(i)).join(',');
  }
  els.processedColRange.value = defaultColumns;
  /* Also reset all column widths to auto (undo any manual drag adjustments) */
  resetAllColumnWidths();
  applyProcessedColumnExpression(defaultColumns);
}

/* Reset all tables back to auto column widths (undo freeze + manual drag) */
function resetAllColumnWidths() {
  document.querySelectorAll('table.resizable-table').forEach((table) => {
    delete table.dataset.frozen;
    table.style.removeProperty('min-width');
    table.style.removeProperty('width');
    table.querySelectorAll('th, td').forEach((cell) => {
      cell.style.removeProperty('width');
      cell.style.removeProperty('min-width');
      cell.style.removeProperty('max-width');
    });
    table.querySelectorAll('colgroup col').forEach((col) => {
      col.style.removeProperty('width');
    });
  });
}

function saveDefaultProcessedColumns() {
  const value = (els.processedColRange.value || '').trim() || FALLBACK_DEFAULT_COLUMNS;
  localStorage.setItem(DEFAULT_COLUMNS_STORAGE_KEY, value);
  els.processedColRange.value = value;
  applyProcessedColumnExpression(value);
  alert(`已更新默认展示列为：${value}`);
}

// ---------- Column range parser ----------
function registerChartZoomPlugin() {
  if (typeof Chart === 'undefined') return;
  const zoomPlugin = window.ChartZoom || window.chartjsPluginZoom;
  if (!zoomPlugin) {
    console.warn('chartjs-plugin-zoom is not available');
    return;
  }
  try {
    Chart.register(zoomPlugin);
  } catch {
    // 重复注册时直接忽略，保证刷新/重载场景稳定。
  }
}

function colLetterToIndex(letter) {
  letter = letter.toUpperCase();
  let idx = 0;
  for (let i = 0; i < letter.length; i++) {
    idx = idx * 26 + (letter.charCodeAt(i) - 64);
  }
  return idx - 1;
}
function indexToColLetter(idx) {
  let letter = '';
  idx += 1;
  while (idx > 0) {
    const rem = (idx - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    idx = Math.floor((idx - 1) / 26);
  }
  return letter;
}
function parseColRange(rangeStr) {
  if (!rangeStr || !rangeStr.trim()) return null;
  const parts = rangeStr.trim().split(/[,，;；\s]+/);
  const indices = [];
  for (const part of parts) {
    if (!part) continue;
    const rangeMatch = part.match(/^([A-Za-z]+)-([A-Za-z]+)$/) || part.match(/^(\d+)-(\d+)$/);
    if (rangeMatch) {
      let start, end;
      if (/^[A-Za-z]/.test(rangeMatch[1])) {
        start = colLetterToIndex(rangeMatch[1]);
        end = colLetterToIndex(rangeMatch[2]);
      } else {
        start = parseInt(rangeMatch[1], 10) - 1;
        end = parseInt(rangeMatch[2], 10) - 1;
      }
      if (start > end) [start, end] = [end, start];
      for (let i = start; i <= end; i++) {
        if (!indices.includes(i)) indices.push(i);
      }
    } else if (/^[A-Za-z]+$/.test(part)) {
      const idx = colLetterToIndex(part);
      if (!indices.includes(idx)) indices.push(idx);
    } else if (/^\d+$/.test(part)) {
      const idx = parseInt(part, 10) - 1;
      if (!indices.includes(idx) && idx >= 0) indices.push(idx);
    }
  }
  return indices.length > 0 ? indices.sort((a, b) => a - b) : null;
}

// ---------- IndexedDB helpers ----------
function openDb() {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME, { keyPath: 'id' });
      }
      if (!db.objectStoreNames.contains(HISTORY_STORE_NAME)) {
        db.createObjectStore(HISTORY_STORE_NAME, { keyPath: 'id' });
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}
function runStoreRequest(store, method, ...args) {
  return new Promise((resolve, reject) => {
    const req = store[method](...args);
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}
async function dbGetAll() {
  const db = await openDb();
  const tx = db.transaction(STORE_NAME, 'readonly');
  return runStoreRequest(tx.objectStore(STORE_NAME), 'getAll');
}
async function dbGet(id) {
  const db = await openDb();
  const tx = db.transaction(STORE_NAME, 'readonly');
  return runStoreRequest(tx.objectStore(STORE_NAME), 'get', id).then((result) => result || null);
}
async function dbPut(record) {
  const db = await openDb();
  const tx = db.transaction(STORE_NAME, 'readwrite');
  return runStoreRequest(tx.objectStore(STORE_NAME), 'put', record);
}
async function dbDelete(id) {
  const db = await openDb();
  const tx = db.transaction(STORE_NAME, 'readwrite');
  await runStoreRequest(tx.objectStore(STORE_NAME), 'delete', id);
}
async function openHistoryDB() {
  return openDb();
}
async function getAllHistoryEntries() {
  const db = await openHistoryDB();
  const tx = db.transaction(HISTORY_STORE_NAME, 'readonly');
  const items = await runStoreRequest(tx.objectStore(HISTORY_STORE_NAME), 'getAll');
  return Array.isArray(items) ? items : [];
}
async function getHistoryEntry(id) {
  if (!id) return null;
  const db = await openHistoryDB();
  const tx = db.transaction(HISTORY_STORE_NAME, 'readonly');
  const item = await runStoreRequest(tx.objectStore(HISTORY_STORE_NAME), 'get', id);
  return item || null;
}
async function deleteHistoryEntryCache(id) {
  if (!id) return;
  const db = await openHistoryDB();
  const tx = db.transaction(HISTORY_STORE_NAME, 'readwrite');
  await runStoreRequest(tx.objectStore(HISTORY_STORE_NAME), 'delete', id);
}
async function clearAllHistoryEntries() {
  const db = await openHistoryDB();
  const tx = db.transaction(HISTORY_STORE_NAME, 'readwrite');
  await runStoreRequest(tx.objectStore(HISTORY_STORE_NAME), 'clear');
}
async function trimHistoryStore(limit = HISTORY_CACHE_MAX) {
  const items = await getAllHistoryEntries();
  if (items.length <= limit) return;
  items.sort((a, b) => (a.createdAt || 0) - (b.createdAt || 0));
  const extra = items.length - limit;
  for (let i = 0; i < extra; i += 1) {
    await deleteHistoryEntryCache(items[i].id);
  }
}
async function saveHistoryEntry(entry) {
  const normalized = {
    ...entry,
    datasets: Array.isArray(entry.datasets) ? entry.datasets.slice(0, BATCH_MAX) : [],
  };
  const db = await openHistoryDB();
  const tx = db.transaction(HISTORY_STORE_NAME, 'readwrite');
  await runStoreRequest(tx.objectStore(HISTORY_STORE_NAME), 'put', normalized);
  await trimHistoryStore(HISTORY_CACHE_MAX);
  return normalized.id;
}

// ---------- Utilities ----------
function normalizeCellValue(value) {
  if (value === undefined || value === null) return '';
  if (typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') return value;
  if (value instanceof Date) return value;
  // xlsx-populate RichText: cell.value() may return a RichText object.
  if (typeof value.text === 'function') return value.text();
  if (typeof value.text === 'string') return value.text;
  try { return String(value); } catch { return ''; }
}
function normalizeCell(value) {
  const normalized = normalizeCellValue(value);
  return normalized instanceof Date ? normalized.toISOString() : String(normalized);
}
function parseCsvText(text) {
  const result = Papa.parse(text, { skipEmptyLines: false });
  return result.data.map((row) => row.map(normalizeCell));
}
function getRowCount(rows) { return rows.length; }
function getColCount(rows) { return rows.reduce((max, row) => Math.max(max, row.length), 0); }

function formatSize(bytes) {
  if (!bytes && bytes !== 0) return '-';
  if (bytes >= 1024 * 1024) return `${(bytes / 1024 / 1024).toFixed(2)} MB`;
  if (bytes >= 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${bytes} B`;
}
function formatTime(ts) {
  if (!ts) return '-';
  const d = new Date(ts);
  const pad = (n) => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
}
function formatDateTime(ts) {
  if (!ts) return '-';
  const d = new Date(ts);
  const pad = (n) => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
}
function estimateJsonSize(value) {
  try {
    return new Blob([JSON.stringify(value)]).size;
  } catch {
    return Number.POSITIVE_INFINITY;
  }
}
function scrollToEl(el, block = 'start') {
  if (el && typeof el.scrollIntoView === 'function') {
    el.scrollIntoView({ behavior: 'smooth', block });
  }
}

function escapeHtml(str) {
  return String(str === null || str === undefined ? '' : str).replace(/[&<>"']/g, (ch) => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;',
  }[ch]));
}

// ---------- Number helpers ----------
function isNumericLike(v) {
  if (typeof v === 'number') return Number.isFinite(v);
  if (v === null || v === undefined) return false;
  const s = String(v).trim();
  if (s === '') return false;
  return NUMERIC_RE.test(s);
}
function toNumberOrNull(v) {
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  if (v === null || v === undefined) return null;
  const s = String(v).trim();
  if (s === '' || !NUMERIC_RE.test(s)) return null;
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
}
function formatNumeric2(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'number') return Number.isFinite(v) ? v.toFixed(2) : '';
  const s = String(v);
  const trimmed = s.trim();
  if (trimmed === '') return '';
  if (NUMERIC_RE.test(trimmed)) {
    const n = Number(trimmed);
    if (Number.isFinite(n)) return n.toFixed(2);
  }
  return s;
}

function computeNumericColumnMap(rows, colIndices) {
  const map = new Map();
  for (const ci of colIndices) {
    let numericCount = 0;
    let nonEmpty = 0;
    for (const row of rows) {
      const v = ci < row.length ? row[ci] : '';
      if (v === '' || v === null || v === undefined) continue;
      nonEmpty += 1;
      if (isNumericLike(v)) numericCount += 1;
    }
    map.set(ci, nonEmpty >= 2 && numericCount / nonEmpty >= 0.7);
  }
  return map;
}

// ---------- Operation history ----------
function getHistory() {
  return Array.isArray(state.historyItems) ? state.historyItems : [];
}

async function loadHistoryFromCloud() {
  const client = await getSupabaseClient();
  const { data, error } = await client.from('history').select('*').order('created_at', { ascending: false }).limit(HISTORY_MAX);
  if (error) throw error;
  state.historyItems = (data || []).map((item) => ({
    id: item.id,
    time: Date.parse(item.created_at),
    action: '结果导出',
    fileName: item.filename || '',
    projectName: item.template_name || '',
    rowCount: Number(item.rows || 0),
    colCount: Number(item.cols || 0),
    datasetCount: 0,
    historyStoreId: item.id,
    historyCacheSummary: '云端已保存操作记录；本机保留可回溯结果缓存。',
  }));
  renderHistory();
}

async function addHistoryEntry(entry) {
  if (isGuestMode()) {
    const record = {
      id: entry.historyStoreId || entry.id || crypto.randomUUID(),
      time: Date.now(),
      action: entry.action || '导出',
      fileName: entry.fileName || '',
      projectName: entry.projectName || '游客体验',
      rowCount: Number(entry.rowCount || 0),
      colCount: Number(entry.colCount || 0),
      datasetCount: entry.datasetCount || 0,
      historyStoreId: entry.historyStoreId || '',
      historyCacheSummary: entry.historyCacheSummary || '仅保存在当前设备，不会同步公共数据。',
    };
    state.historyItems.unshift(record);
    if (state.historyItems.length > HISTORY_MAX) state.historyItems.length = HISTORY_MAX;
    renderHistory();
    return record;
  }
  const client = await getSupabaseClient();
  const user = window.powerAuth.getUser();
  const payload = {
    id: entry.historyStoreId || entry.id || crypto.randomUUID(),
    user_id: user.id,
    filename: entry.fileName || '',
    template_name: entry.projectName || '',
    rows: Number(entry.rowCount || 0),
    cols: Number(entry.colCount || 0),
  };
  const { data, error } = await client.from('history').insert(payload).select().single();
  if (error) throw error;
  const record = {
    id: data.id,
    time: Date.parse(data.created_at),
    action: entry.action || '导出',
    fileName: data.filename,
    projectName: data.template_name,
    rowCount: data.rows,
    colCount: data.cols,
    datasetCount: entry.datasetCount || 0,
    historyStoreId: data.id,
    historyCacheSummary: entry.historyCacheSummary || '云端已保存操作记录。',
  };
  state.historyItems.unshift(record);
  if (state.historyItems.length > HISTORY_MAX) state.historyItems.length = HISTORY_MAX;
  renderHistory();
  return record;
}

async function deleteHistoryEntry(id) {
  const item = getHistory().find((record) => record.id === id);
  if (!isGuestMode()) {
    const client = await getSupabaseClient();
    const { error } = await client.from('history').delete().eq('id', id);
    if (error) throw error;
  }
  state.historyItems = getHistory().filter((record) => record.id !== id);
  if (item && item.historyStoreId) {
    try { await deleteHistoryEntryCache(item.historyStoreId); }
    catch (error) { console.warn('deleteHistoryEntryCache failed', error); }
  }
  renderHistory();
}

async function clearHistory() {
  if (!getHistory().length) return;
  if (!confirm('确定要清空全部历史操作记录和缓存结果吗？该操作不可恢复。')) return;
  if (!isGuestMode()) {
    const client = await getSupabaseClient();
    const user = window.powerAuth.getUser();
    const { error } = await client.from('history').delete().eq('user_id', user.id);
    if (error) throw error;
  }
  state.historyItems = [];
  try {
    await clearAllHistoryEntries();
  } catch (error) {
    console.warn('clearAllHistoryEntries failed', error);
  }
  renderHistory();
}
function renderHistory() {
  const list = getHistory();
  [els.clearHistoryBtn, els.clearHistoryCacheBtn].forEach((btn) => {
    if (!btn) return;
    btn.disabled = list.length === 0;
    btn.classList.toggle('opacity-50', list.length === 0);
    btn.classList.toggle('cursor-not-allowed', list.length === 0);
  });
  if (!list.length) {
    els.historyList.innerHTML = `
      <div class="empty-state rounded-2xl p-4 text-slate-500 bg-white border border-dashed border-slate-200 text-center">
        暂无历史操作记录
      </div>`;
    return;
  }
  els.historyList.innerHTML = list.map((item) => {
    const hasCache = !!item.historyStoreId;
    const cacheSummary = item.historyCacheSummary
      ? `<div class="mt-1 text-xs text-slate-400">${escapeHtml(item.historyCacheSummary)}</div>`
      : '';
    return `
    <div class="history-item rounded-2xl p-4 bg-white border border-slate-200" data-id="${item.id}">
      <div class="flex flex-col md:flex-row md:items-center md:justify-between gap-3">
        <div class="min-w-0">
          <div class="flex items-center gap-2 flex-wrap">
            <span class="material-symbols-outlined text-indigo-600">history</span>
            <div class="font-bold text-slate-900 truncate">${escapeHtml(item.fileName || '未命名 CSV')}</div>
            <span class="text-xs font-semibold px-2 py-0.5 rounded-full bg-indigo-50 text-indigo-700 border border-indigo-100">${escapeHtml(item.action || '导出')}</span>
            ${hasCache ? '<span class="text-[11px] font-semibold px-2 py-0.5 rounded-full bg-emerald-50 text-emerald-700 border border-emerald-100">已缓存结果</span>' : '<span class="text-[11px] font-semibold px-2 py-0.5 rounded-full bg-slate-100 text-slate-500 border border-slate-200">仅留痕</span>'}
          </div>
          <div class="mt-1 text-sm text-slate-500">
            ${formatDateTime(item.time)} · 模板：${escapeHtml(item.projectName || '-')} · ${Number(item.rowCount || 0).toLocaleString('zh-CN')} 行 × ${Number(item.colCount || 0).toLocaleString('zh-CN')} 列${item.datasetCount ? ` · ${item.datasetCount} 组数据` : ''}
          </div>
          ${cacheSummary}
        </div>
        <div class="flex gap-2 flex-wrap justify-end">
          <button class="template-btn template-btn-secondary" data-action="restore-history" data-id="${item.id}">回溯</button>
          <button class="template-btn template-btn-primary" data-action="download-history" data-id="${item.id}">下载</button>
          <button class="template-btn template-btn-danger" data-action="delete-history" data-id="${item.id}">删除</button>
        </div>
      </div>
    </div>`;
  }).join('');
}

function slugifyProjectName(name) { return `p_${name.replace(/\s+/g, '_')}`; }

// ---------- Dataset model ----------
function genDatasetId() { return `ds_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`; }
function getActiveDataset() { return state.datasets.find((d) => d.id === state.activeDatasetId) || null; }
function syncActiveDatasetToState() {
  const ds = getActiveDataset();
  if (!ds) {
    state.csvRows = [];
    state.fileName = '';
    state.csvHeaderRowIndex = -1;
    state.csvDataStartRow = -1;
    state.processedRows = [];
    state.processedMerges = [];
    state.workbookBlob = null;
    return;
  }
  state.csvRows = ds.csvRows;
  state.fileName = ds.fileName;
  state.csvHeaderRowIndex = ds.csvHeaderRowIndex;
  state.csvDataStartRow = ds.csvDataStartRow;
  state.processedRows = ds.processedRows;
  state.processedMerges = ds.processedMerges;
  state.workbookBlob = ds.workbookBlob;
}
function setActiveDataset(id) {
  state.activeDatasetId = id;
  syncActiveDatasetToState();
}

function hasReadyInput() {
  // A dataset is exportable when it has CSV rows AND a resolvable project template
  // — either its own per-file project or the global default active project.
  return state.datasets.some((d) => d.csvRows && d.csvRows.length > 0 && (d.projectId || state.activeProject));
}
function hasAnyProcessed() {
  return state.datasets.some((d) => d.processedRows && d.processedRows.length > 0);
}

// ---------- CSV header detection ----------
function detectHeaderRow(rows) {
  const limit = Math.min(rows.length, 20);
  let firstDataRow = -1;
  for (let i = 0; i < limit; i++) {
    const cell0 = (rows[i][0] || '').trim();
    if (cell0 !== '' && NUMERIC_RE.test(cell0)) { firstDataRow = i; break; }
  }
  if (firstDataRow < 0) return { headerRowIndex: 0, dataStartRow: 1 };

  let hdr = -1;
  for (let i = firstDataRow - 1; i >= 0; i--) {
    const cell0 = (rows[i][0] || '').trim();
    if (cell0 !== '' && !NUMERIC_RE.test(cell0)) { hdr = i; break; }
  }
  if (hdr < 0) {
    for (let i = firstDataRow - 1; i >= 0; i--) {
      const hasContent = rows[i].some((c) => (c || '').trim() !== '');
      if (hasContent) { hdr = i; break; }
    }
  }
  if (hdr < 0) hdr = 0;
  return { headerRowIndex: hdr, dataStartRow: firstDataRow };
}

// ---------- State refresh ----------
function updateSummary() {
  const rowCount = getRowCount(state.csvRows);
  const hasProcessed = state.processedRows.length > 0;
  const ready = hasReadyInput();
  const anyProcessed = hasAnyProcessed();
  const nDatasets = state.datasets.length;

  els.activeProject.textContent = state.activeProject ? state.activeProject.name : '未选择';
  els.activeTemplateChip.textContent = state.activeProject ? `当前模板：${state.activeProject.name}` : '未选择项目模板';
  els.fileName.textContent = nDatasets > 1 ? `${nDatasets} 个 CSV 文件` : (state.fileName || '未上传');
  els.previewStatus.textContent = rowCount ? `已载入 ${rowCount} 行` : '暂无数据';
  if (rowCount && nDatasets > 1) {
    const options = state.datasets.map((d) =>
      `<option value="${d.id}" ${d.id === state.activeDatasetId ? 'selected' : ''}>${escapeHtml(d.fileName)}</option>`
    ).join('');
    els.previewStatus.innerHTML = `<span class="current-ds-hint">当前预览：<select class="ds-switch-select" data-target="csv">${options}</select></span> · 已载入 ${rowCount} 行`;
  }
  if (hasProcessed && nDatasets > 1) {
    // Detect multi-project scenario for a more accurate status message
    const processedDs = state.datasets.filter((d) => d.processedRows && d.processedRows.length);
    const distinctPids = new Set(processedDs.map((d) => d.projectId || '__unassigned__'));
    if (distinctPids.size >= 2) {
      els.processedStatus.innerHTML = `<span class="current-ds-hint">已按项目分栏展示（${distinctPids.size} 个项目 · ${processedDs.length} 组数据）</span>`;
    } else {
      const options = state.datasets.map((d) =>
        `<option value="${d.id}" ${d.id === state.activeDatasetId ? 'selected' : ''}>${escapeHtml(d.fileName)}</option>`
      ).join('');
      els.processedStatus.innerHTML = `<span class="current-ds-hint">当前预览：<select class="ds-switch-select" data-target="processed">${options}</select></span> · 已加载 ${state.processedRows.length} 行`;
    }
  } else {
    els.processedStatus.textContent = hasProcessed ? `已加载 ${state.processedRows.length} 行` : '尚未生成';
  }

  // A project is considered selected if there's a global default OR any file has
  // its own per-file project assigned.
  const hasAnyProject = !!state.activeProject || state.datasets.some((d) => d.projectId);

  els.mainStatus.textContent = !hasAnyProject
    ? '未选模板'
    : !ready
      ? '待上传 CSV'
      : anyProcessed
        ? '已生成结果'
        : '就绪';

  els.exportBtn.disabled = !ready;
  if (els.processedAddCompareBtn) els.processedAddCompareBtn.disabled = !hasProcessed;
  if (els.compareAllBtn) {
    els.compareAllBtn.disabled = !anyProcessed || nDatasets < 2;
    els.compareAllBtn.classList.toggle('hidden', nDatasets < 2);
  }
  if (els.downloadAllBtn) {
    els.downloadAllBtn.classList.toggle('hidden', !(anyProcessed && nDatasets > 1));
  }

  // Detect distinct projects across uploaded datasets (for multi-project scenarios)
  const distinctProjectIds = new Set(
    state.datasets.filter((d) => d.projectId).map((d) => d.projectId)
  );
  const multiProject = distinctProjectIds.size > 1;
  const missingProject = state.datasets.some((d) => d.csvRows && d.csvRows.length && !d.projectId);

  if (!hasAnyProject) {
    els.downloadTip.textContent = '请先选择或上传一个项目模板（也可为每个文件单独选择）。';
  } else if (!ready) {
    const tipName = state.activeProject ? state.activeProject.name : '所选项目';
    els.downloadTip.textContent = `已选择项目模板：${tipName}。请继续上传 CSV（支持一次批量上传多个）。`;
  } else if (anyProcessed) {
    els.downloadTip.textContent = nDatasets > 1
      ? (multiProject
          ? `已生成 ${nDatasets} 组结果（涉及 ${distinctProjectIds.size} 个不同项目）。可切换上方数据组预览，或用"下载全部结果"批量下载。`
          : `已生成 ${nDatasets} 组结果。可切换上方数据组预览，或用"下载全部结果"批量下载。`)
      : '结果已生成。可点击下方"预览结果"或"下载 XLSX"。';
  } else if (missingProject) {
    els.downloadTip.textContent = '部分文件尚未指定项目模板，请在上方文件列表为每个文件选择项目后再导出。';
  } else {
    els.downloadTip.textContent = nDatasets > 1
      ? (multiProject
          ? `共 ${nDatasets} 组 CSV，涉及 ${distinctProjectIds.size} 个不同项目模板，点击"结果导出"按对应模板批量生成。`
          : `模板已选，共 ${nDatasets} 组 CSV 待处理，点击"结果导出"批量生成。`)
      : '模板和 CSV 已就绪，点击"结果导出"开始处理。';
  }

  if (anyProcessed) els.resultActions.classList.remove('hidden');
  else els.resultActions.classList.add('hidden');

  renderDatasetTabs();
  updateCsvFileDisplay();
  syncProjectSelect();
  syncPreviewSectionVisibility();
}

// Builds <option> list for a per-file project dropdown, marking the dataset's
// current project as selected.
function buildDatasetProjectOptions(selectedId) {
  const opts = ['<option value="">— 默认（跟随全局项目）—</option>'];
  for (const it of state.templateItems) {
    const sel = it.id === selectedId ? ' selected' : '';
    opts.push(`<option value="${escapeHtml(it.id)}"${sel}>${escapeHtml(it.name)}</option>`);
  }
  return opts.join('');
}

// Renders one uploaded-file line with its own project selector.
function renderCsvFileLine(d, i, opts = {}) {
  const { active = false, showIdx = true } = opts;
  const color = DS_COLORS[i % DS_COLORS.length];
  const idxBadge = showIdx
    ? `<span class="csv-file-idx" style="background:${color}">#${i + 1}</span>`
    : '';
  return `<div class="csv-file-line ${active ? 'csv-file-line-active' : ''}">
      ${idxBadge}
      <span class="csv-file-name" title="${escapeHtml(d.fileName)}">${escapeHtml(d.fileName)}</span>
      <select class="csv-file-project-select" data-action="ds-project" data-ds-id="${escapeHtml(d.id)}" title="为该文件选择项目模板">
        ${buildDatasetProjectOptions(d.projectId || '')}
      </select>
    </div>`;
}

function updateCsvFileDisplay() {
  const ds = getActiveDataset();
  const n = state.datasets.length;
  if (n > 0 && ds) {
    els.csvDropzone.classList.add('hidden');
    els.csvFileInfo.classList.remove('hidden');
    if (n > 1) {
      els.csvFileNameDisplay.style.whiteSpace = 'normal';
      const activeIdx = state.datasets.findIndex((d) => d.id === state.activeDatasetId);
      els.csvFileNameDisplay.innerHTML = state.datasets.map((d, i) =>
        renderCsvFileLine(d, i, { active: d.id === state.activeDatasetId, showIdx: true })
      ).join('');
      const rowCount = getRowCount(ds.csvRows);
      const colCount = getColCount(ds.csvRows);
      els.csvFileMetaDisplay.textContent = `共 ${n} 组数据 · 当前预览 #${activeIdx + 1}：${rowCount} 行 × ${colCount} 列 · 可为每个文件单独选择项目模板`;
    } else {
      els.csvFileNameDisplay.style.whiteSpace = 'normal';
      els.csvFileNameDisplay.innerHTML = renderCsvFileLine(ds, 0, { active: false, showIdx: false });
      const rowCount = getRowCount(ds.csvRows);
      const colCount = getColCount(ds.csvRows);
      els.csvFileMetaDisplay.textContent = `${rowCount} 行 × ${colCount} 列 · 可为该文件单独选择项目模板`;
    }
  } else {
    els.csvDropzone.classList.remove('hidden');
    els.csvFileInfo.classList.add('hidden');
  }
}

function syncProjectSelect() {
  if (!els.projectSelect) return;
  const activeId = state.activeProject ? state.activeProject.id : '';
  els.projectSelect.value = activeId || '';
  // Enable/disable template download button
  if (els.downloadTemplateBtn) {
    els.downloadTemplateBtn.disabled = !activeId;
  }
}

// ---------- Dataset tabs (multi-group preview) ----------
function renderDatasetTabs() {
  if (!els.datasetTabs) return;
  const ds = state.datasets;
  if (ds.length <= 1) {
    els.datasetTabs.classList.add('hidden');
    els.datasetTabs.innerHTML = '';
    return;
  }
  els.datasetTabs.classList.remove('hidden');
  const chips = ds.map((d, i) => {
    const active = d.id === state.activeDatasetId;
    const done = !!(d.processedRows && d.processedRows.length);
    const color = DS_COLORS[i % DS_COLORS.length];
    return `<div class="ds-tab ${active ? 'ds-tab-active' : ''}" data-action="pick-dataset" data-id="${d.id}" title="${escapeHtml(d.fileName)}">
      <span class="ds-dot" style="background:${done ? color : '#cbd5e1'}"></span>
      <span class="ds-name">${escapeHtml(d.fileName)}</span>
      ${done
        ? `<button class="ds-dl" data-action="dl-dataset" data-id="${d.id}" title="下载此组结果"><span class="material-symbols-outlined" style="font-size:14px">download</span></button>`
        : '<span class="ds-pending">待导出</span>'}
    </div>`;
  }).join('');
  els.datasetTabs.innerHTML = `<span class="ds-tabs-label">共 ${ds.length} 组数据：</span>${chips}<span class="ds-tabs-tip">💡 点击切换预览数据组</span>`;
}

// ---------- CSV preview: column search + rendering ----------
function performColumnSearch() {
  const kw = (els.csvColSearch.value || '').trim();
  state.csvSearchKeyword = kw;
  state.csvSearchMode = 'manual';
  if (!state.csvRows.length) {
    state.csvMatchedCols = [];
    updateMatchInfoAndPicker();
    renderCsvPreview();
    return;
  }
  if (state.csvHeaderRowIndex < 0) {
    const d = detectHeaderRow(state.csvRows);
    state.csvHeaderRowIndex = d.headerRowIndex;
    state.csvDataStartRow = d.dataStartRow;
  }
  const header = state.csvRows[state.csvHeaderRowIndex] || [];
  const maxCols = getColCount(state.csvRows);

  if (!kw) {
    state.csvMatchedCols = [];
    updateMatchInfoAndPicker();
    renderCsvPreview();
    return;
  }
  const kwLower = kw.toLowerCase();
  const matched = [];
  for (let c = 0; c < maxCols; c++) {
    const cell = (header[c] || '').toString().toLowerCase();
    if (cell && cell.includes(kwLower)) matched.push(c);
  }
  state.csvMatchedCols = matched;
  state.csvChartSelectedCols = matched.slice(0, 4);
  updateMatchInfoAndPicker();
  renderCsvPreview();
}

function resetColumnSearch() {
  els.csvColSearch.value = '';
  state.csvSearchKeyword = '';
  state.csvSearchMode = 'manual';
  state.csvMatchedCols = [];
  state.csvChartSelectedCols = [];
  clearChart();
  updateMatchInfoAndPicker();
  renderCsvPreview();
}

function updateMatchInfoAndPicker() {
  const kw = state.csvSearchKeyword;
  const matched = state.csvMatchedCols || [];
  if (!kw) {
    els.csvMatchInfo.textContent = '未搜索，默认显示前 40 列（超长列名点击表头查看完整名称）。';
    els.csvColPickerWrap.classList.add('hidden');
    return;
  }
  if (!matched.length) {
    els.csvMatchInfo.textContent = `关键字"${kw}"未匹配到任何列（表头行：${state.csvHeaderRowIndex + 1}）。`;
    els.csvColPickerWrap.classList.add('hidden');
    return;
  }
  const header = state.csvRows[state.csvHeaderRowIndex] || [];
  const selectedSet = new Set(state.csvChartSelectedCols);
  const activeMetric = state.channelMetricType || METRIC_CURRENT;
  const metricCols = state.channelMetricCols && state.channelMetricCols[activeMetric] ? state.channelMetricCols[activeMetric] : [];
  if (state.csvSearchMode === 'channel') {
    if (metricCols.length) {
      els.csvMatchInfo.textContent = `关键字"${kw}"匹配到 ${matched.length} 列；当前指标“${METRIC_LABELS[activeMetric]}”可用 ${metricCols.length} 列，已在图表中按该指标展示。`;
    } else {
      els.csvMatchInfo.textContent = `关键字"${kw}"匹配到 ${matched.length} 列，但当前指标“${METRIC_LABELS[activeMetric]}”未找到，所以不会拿其他列冒充该指标绘图。可切换到其他指标查看。`;
    }
  } else {
    els.csvMatchInfo.textContent = `关键字"${kw}"匹配到 ${matched.length} 列，已在表格中高亮。勾选下方列后可生成折线图/柱状图。`;
  }
  els.csvColPickerWrap.classList.remove('hidden');
  els.csvColCheckList.innerHTML = matched.map((c) => {
    const name = header[c] || `(空)`;
    const label = `${indexToColLetter(c)} · ${name}`;
    const isSel = selectedSet.has(c);
    return `<label class="col-chip ${isSel ? 'selected' : ''}" data-col="${c}" title="${escapeHtml(name)}">
      <input type="checkbox" ${isSel ? 'checked' : ''} data-col="${c}" />
      <span>${escapeHtml(label)}</span>
    </label>`;
  }).join('');
}

function buildTruncateHeaderHtml(colLetter, colIdx, headerText) {
  const label = headerText || '—';
  return `<div class="th-letter">${colLetter}<span class="th-idx">(${colIdx + 1})</span></div>
    <span class="th-truncate" data-full="${escapeHtml(label)}" data-letter="${colLetter}" data-idx="${colIdx + 1}" title="${escapeHtml(label)}">${escapeHtml(label)}</span>`;
}

function isProcessedCenteredMetricCol(ci) {
  return ci === COL_M_VAVG - 1 || ci === COL_N_IAVG - 1 || ci === COL_O_PAVG - 1;
}

function clampColumnWidth(width) {
  return Math.min(500, Math.max(40, width));
}

function setColumnWidth(th, width) {
  const nextWidth = clampColumnWidth(width);
  const table = th.closest('table');
  const colKey = th.dataset.resizeCol;
  if (!table || !colKey) return;
  /* Set width on the <col> element (authoritative for table-layout:fixed) */
  const col = table.querySelector(`colgroup col[data-col="${colKey}"]`);
  if (col) {
    col.style.width = `${nextWidth}px`;
  }
  /* Also sync th so resizer position stays correct */
  th.style.width = `${nextWidth}px`;
}

function updateResizeGuide(table, th, width) {
  const tableRect = table.getBoundingClientRect();
  const thRect = th.getBoundingClientRect();
  const guideLeft = thRect.left - tableRect.left + width;
  table.style.setProperty('--resize-guide-left', `${guideLeft}px`);
}

function measureColumnBestWidth(table, th) {
  const colKey = th.dataset.resizeCol;
  if (!colKey) return clampColumnWidth(th.getBoundingClientRect().width);
  const cells = table.querySelectorAll(`[data-resize-col="${colKey}"]`);
  if (!cells.length) return clampColumnWidth(th.getBoundingClientRect().width);

  const probe = document.createElement('span');
  probe.className = 'col-measure-probe';
  document.body.appendChild(probe);

  let maxWidth = 0;
  cells.forEach((cell) => {
    const text = (cell.textContent || '').trim();
    probe.textContent = text || '—';
    const style = window.getComputedStyle(cell);
    probe.style.font = style.font;
    probe.style.fontWeight = style.fontWeight;
    probe.style.fontVariantNumeric = style.fontVariantNumeric;
    probe.style.letterSpacing = style.letterSpacing;
    maxWidth = Math.max(maxWidth, probe.getBoundingClientRect().width);
  });

  document.body.removeChild(probe);
  const computed = window.getComputedStyle(th);
  const paddingX = (parseFloat(computed.paddingLeft) || 0) + (parseFloat(computed.paddingRight) || 0);
  return clampColumnWidth(Math.ceil(maxWidth + paddingX + 18));
}

function applyStickyHeaderOffsets(table) {
  if (!table) return;
  const rows = Array.from(table.querySelectorAll('thead tr'));
  let top = 0;
  rows.forEach((tr) => {
    const height = tr.getBoundingClientRect().height || tr.offsetHeight || 0;
    tr.querySelectorAll('th').forEach((th) => {
      th.style.top = `${top}px`;
      th.classList.add('sticky-head');
    });
    top += height;
  });
}

function applyStickyColumns(root = document) {
  /* M 列 sticky 已移除（与合并单元格冲突），此函数保留为空壳以避免调用处报错 */
  const scope = root && typeof root.querySelectorAll === 'function' ? root : document;
  scope.querySelectorAll('table.resizable-table').forEach((table) => {
    applyStickyHeaderOffsets(table);
  });
}

function initResizableTables(root = document) {
  const tables = root.querySelectorAll('table.resizable-table');
  tables.forEach((table) => {
    table.style.tableLayout = 'fixed';
    table.dataset.resized = '1';
    delete table.dataset.frozen;

    /* Ensure a <colgroup> exists with one <col> per displayed column.
       Collect ALL non-merged ths (colspan<=1) from the entire thead — they represent individual columns
       regardless of which header row they're in (some have rowspan=2 in the first row). */
    let colgroup = table.querySelector('colgroup');
    if (colgroup) colgroup.remove();
    colgroup = document.createElement('colgroup');
    const thead = table.querySelector('thead');
    const individualThs = thead
      ? [...thead.querySelectorAll('th')].filter(t => (t.colSpan || 1) <= 1)
      : [...table.querySelectorAll('th')].filter(t => (t.colSpan || 1) <= 1);
    individualThs.forEach((th) => {
      const col = document.createElement('col');
      const key = th.dataset.resizeCol || '';
      col.dataset.col = key;
      // Give value columns (Vavg/Iavg/Pavg) a guaranteed minimum width
      if (th.classList.contains('value-col-full')) {
        col.style.width = '100px';
      }
      colgroup.appendChild(col);
    });
    table.prepend(colgroup);

    /* Only add resizers to non-merged ths (colspan <= 1) */
    individualThs.forEach((th) => {
      th.querySelectorAll(':scope > .col-resizer').forEach((old) => old.remove());
      const resizer = document.createElement('div');
      resizer.className = 'col-resizer';
      resizer.title = '拖动调整列宽，双击按内容自动适配';
      resizer.addEventListener('click', (event) => event.stopPropagation());
      resizer.addEventListener('dblclick', (event) => {
        event.preventDefault();
        event.stopPropagation();
        const bestWidth = measureColumnBestWidth(table, th);
        setColumnWidth(th, bestWidth);
      });
      const startResize = (clientX) => {
        /* Freeze all col widths on first drag so other columns stay put */
        if (!table.dataset.frozen) {
          table.dataset.frozen = '1';
          let totalW = 0;
          individualThs.forEach((t) => {
            const w = t.getBoundingClientRect().width;
            totalW += w;
            const k = t.dataset.resizeCol || '';
            const c = table.querySelector(`colgroup col[data-col="${k}"]`);
            if (c) c.style.width = `${w}px`;
            t.style.width = `${w}px`;
          });
          /* Switch table from 100% to exact pixel width so browser won't redistribute */
          table.style.width = `${totalW}px`;
        }
        const startX = clientX;
        const startWidth = th.getBoundingClientRect().width;
        table.classList.add('is-col-resizing');
        th.classList.add('is-resizing');
        document.body.classList.add('col-resizing');
        updateResizeGuide(table, th, startWidth);
        const onMove = (moveEvent) => {
          const moveX = moveEvent.touches ? moveEvent.touches[0].clientX : moveEvent.clientX;
          const width = clampColumnWidth(startWidth + moveX - startX);
          setColumnWidth(th, width);
          /* Update table total width = sum of all frozen col widths */
          let total = 0;
          table.querySelectorAll('colgroup col').forEach((c) => {
            total += parseFloat(c.style.width) || 0;
          });
          if (total > 0) table.style.width = `${total}px`;
          updateResizeGuide(table, th, width);
        };
        const onUp = () => {
          table.classList.remove('is-col-resizing');
          th.classList.remove('is-resizing');
          table.style.removeProperty('--resize-guide-left');
          document.body.classList.remove('col-resizing');
          document.removeEventListener('mousemove', onMove);
          document.removeEventListener('mouseup', onUp);
          document.removeEventListener('touchmove', onMove);
          document.removeEventListener('touchend', onUp);
          document.removeEventListener('touchcancel', onUp);
        };
        document.addEventListener('mousemove', onMove);
        document.addEventListener('mouseup', onUp);
        document.addEventListener('touchmove', onMove, { passive: false });
        document.addEventListener('touchend', onUp);
        document.addEventListener('touchcancel', onUp);
      };
      resizer.addEventListener('mousedown', (event) => {
        event.preventDefault();
        event.stopPropagation();
        startResize(event.clientX);
      });
      resizer.addEventListener('touchstart', (event) => {
        event.preventDefault();
        event.stopPropagation();
        if (event.touches && event.touches.length) startResize(event.touches[0].clientX);
      }, { passive: false });
      th.appendChild(resizer);
    });
    applyStickyHeaderOffsets(table);
  });
}

function renderCsvPreview() {
  const headEl = els.tableHead;
  const bodyEl = els.tableBody;
  headEl.innerHTML = '';
  bodyEl.innerHTML = '';
  if (!state.csvRows.length) return;

  const maxCols = getColCount(state.csvRows);
  const matchedSet = new Set(state.csvMatchedCols || []);

  let colIndices;
  if (state.csvSearchKeyword && matchedSet.size > 0) {
    colIndices = [0, ...state.csvMatchedCols.filter((c) => c !== 0)];
  } else {
    colIndices = [];
    for (let i = 0; i < Math.min(maxCols, 40); i++) colIndices.push(i);
  }

  const preLines = Math.max(5, state.csvDataStartRow + 1);
  const preview = state.csvRows.slice(0, Math.min(state.csvRows.length, preLines + 80));

  const header = state.csvRows[state.csvHeaderRowIndex] || [];
  const trh = document.createElement('tr');
  for (const ci of colIndices) {
    const th = document.createElement('th');
    const isFirst = ci === 0;
    if (isFirst) th.classList.add('col-first');
    if (matchedSet.has(ci)) th.classList.add('col-matched');
    th.dataset.resizeCol = String(ci);
    const hdrText = header[ci] || '';
    th.innerHTML = buildTruncateHeaderHtml(indexToColLetter(ci), ci, hdrText);
    trh.appendChild(th);
  }
  headEl.appendChild(trh);

  preview.forEach((row, rIdx) => {
    const tr = document.createElement('tr');
    if (rIdx === state.csvHeaderRowIndex) {
      tr.style.background = '#fff8e1';
      tr.style.fontWeight = '700';
    }
    for (const ci of colIndices) {
      const td = document.createElement('td');
      const isFirst = ci === 0;
      if (isFirst) td.classList.add('col-first');
      if (matchedSet.has(ci)) td.classList.add('col-matched');
      td.dataset.resizeCol = String(ci);
      const val = ci < row.length ? row[ci] : '';
      let displayText = '';
      if (rIdx === state.csvHeaderRowIndex) {
        displayText = val === '' ? '' : normalizeCell(val);
      } else {
        displayText = formatNumeric2(val);
      }
      td.textContent = displayText;
      // Hover to see full content (even when truncated by column resize)
      td.title = displayText;
      tr.appendChild(td);
    }
    bodyEl.appendChild(tr);
  });
  initResizableTables();
}

// ---------- Chart rendering ----------
function clearChart() {
  if (state.chartInstance) {
    state.chartInstance.destroy();
    state.chartInstance = null;
  }
  els.chartContainer.classList.add('hidden');
}

function showChartPlaceholder(title, meta) {
  if (state.chartInstance) {
    try { state.chartInstance.destroy(); } catch { /* noop */ }
    state.chartInstance = null;
  }
  if (els.chartContainer) els.chartContainer.classList.remove('hidden');
  if (els.chartTitle) els.chartTitle.textContent = title || '数据图表';
  if (els.chartMeta) els.chartMeta.textContent = meta || '';
  updateChartMetricSelector();
  const ctx = els.csvChart && els.csvChart.getContext ? els.csvChart.getContext('2d') : null;
  if (ctx) ctx.clearRect(0, 0, els.csvChart.width, els.csvChart.height);
}

function getChartZoomOptions() {
  return {
    pan: {
      enabled: true,
      mode: 'xy',
    },
    zoom: {
      wheel: { enabled: true },
      pinch: { enabled: true },
      mode: 'xy',
    },
    limits: {
      x: { min: 'original', max: 'original', minRange: 1 },
      y: { min: 'original', max: 'original' },
    },
  };
}

function buildChartOptions(extraPlugins = {}, extraOptions = {}) {
  return {
    responsive: true,
    maintainAspectRatio: false,
    animation: false,
    interaction: { mode: 'index', intersect: false },
    plugins: {
      legend: { position: 'top', labels: { boxWidth: 12, font: { size: 11 } } },
      zoom: getChartZoomOptions(),
      ...extraPlugins,
    },
    ...extraOptions,
  };
}

function bindChartInteractions(chart) {
  if (!chart || !chart.canvas) return;
  chart.canvas.ondblclick = () => {
    if (typeof chart.resetZoom === 'function') chart.resetZoom();
  };
}

function resetCurrentChartZoom() {
  if (state.chartInstance && typeof state.chartInstance.resetZoom === 'function') {
    state.chartInstance.resetZoom();
  }
}

function getChartXY() {
  if (state.csvHeaderRowIndex < 0) {
    const d = detectHeaderRow(state.csvRows);
    state.csvHeaderRowIndex = d.headerRowIndex;
    state.csvDataStartRow = d.dataStartRow;
  }
  const dataRows = state.csvRows.slice(state.csvDataStartRow >= 0 ? state.csvDataStartRow : 1);
  const total = dataRows.length;
  if (!total) return null;

  const step = Math.max(1, Math.ceil(total / CHART_MAX_POINTS));

  const xLabels = [];
  const ySeries = state.csvChartSelectedCols.map(() => []);

  for (let i = 0; i < total; i += step) {
    const row = dataRows[i];
    const xRaw = (row[0] || '').toString().trim();
    xLabels.push(xRaw);
    state.csvChartSelectedCols.forEach((c, seriesIdx) => {
      const v = (row[c] || '').toString().trim();
      let num = null;
      if (v !== '' && NUMERIC_RE.test(v)) {
        const n = Number(v);
        if (Number.isFinite(n)) num = n;
      }
      ySeries[seriesIdx].push(num);
    });
  }
  return { xLabels, ySeries, step, total };
}

function generateChart() {
  if (!state.csvRows.length) { alert('请先上传 CSV。'); return; }
  const selCols = state.csvChartSelectedCols || [];
  if (!selCols.length) { alert('请至少勾选一列作为纵坐标 Y。'); return; }
  const data = getChartXY();
  if (!data) { alert('未获取到数据区，请检查 CSV 内容。'); return; }
  const type = els.chartType.value || 'line';
  const header = state.csvRows[state.csvHeaderRowIndex] || [];
  const xHeaderName = header[0] || 'X 列';

  const palette = ['#4f46e5', '#ec4899', '#10b981', '#f59e0b', '#3b82f6', '#ef4444', '#8b5cf6', '#0ea5e9', '#14b8a6', '#f97316'];
  const datasets = selCols.map((c, i) => {
    const color = palette[i % palette.length];
    return {
      label: `${indexToColLetter(c)} · ${header[c] || '(空)'}`,
      data: data.ySeries[i],
      borderColor: color,
      backgroundColor: type === 'bar' ? color + 'B0' : color + '33',
      pointRadius: type === 'line' ? 0 : undefined,
      tension: 0.15,
      borderWidth: 1.5,
      spanGaps: true,
    };
  });

  clearChart();
  els.chartContainer.classList.remove('hidden');
  // Determine Y-axis label from active metric
  const activeMetric = state.channelMetricType || METRIC_CURRENT;
  const yLabel = METRIC_LABELS[activeMetric] ? `${METRIC_LABELS[activeMetric]} (${METRIC_UNITS[activeMetric]})` : '数值';
  els.chartTitle.textContent = `${type === 'bar' ? '柱状图' : '折线图'}：X = ${xHeaderName}`;
  els.chartMeta.textContent = `数据来源：${state.fileName || 'CSV'} · 共 ${data.total} 个数据点，绘图 ${data.xLabels.length} 点（步长 ${data.step}）`;

  // Show metric selector and update button states
  updateChartMetricSelector();

  const ctx = els.csvChart.getContext('2d');
  state.chartInstance = new Chart(ctx, {
    type,
    data: { labels: data.xLabels, datasets },
    options: buildChartOptions(
      {
        tooltip: { callbacks: { title: (items) => `${xHeaderName}: ${items[0]?.label ?? ''}` } },
      },
      {
        scales: {
          x: {
            title: { display: true, text: xHeaderName, font: { weight: 'bold' } },
            ticks: { autoSkip: true, maxTicksLimit: 12, font: { size: 10 } },
          },
          y: { title: { display: true, text: yLabel, font: { weight: 'bold' } }, ticks: { font: { size: 10 } } },
        },
      }
    ),
  });
  bindChartInteractions(state.chartInstance);
}

function updateChartMetricSelector() {
  if (!els.chartMetricSelector) return;
  const hasAnyMetricCols = Object.values(state.channelMetricCols).some((arr) => arr.length > 0);
  if (!hasAnyMetricCols) {
    els.chartMetricSelector.classList.add('hidden');
    return;
  }
  els.chartMetricSelector.classList.remove('hidden');
  const btns = els.chartMetricSelector.querySelectorAll('.chart-metric-btn');
  btns.forEach((btn) => {
    const metric = btn.dataset.metric;
    const hasCols = (state.channelMetricCols[metric] || []).length > 0;
    btn.classList.toggle('active', metric === state.channelMetricType);
    btn.classList.toggle('disabled-look', !hasCols);
  });
}

// ---------- Locate a sampling channel in CSV raw data and chart it ----------
function locateChannelInCsvAndChart(datasetId, channel) {
  const ds = state.datasets.find((d) => d.id === datasetId);
  if (ds && ds.rawCsvMissing) {
    alert('原始 CSV 未缓存，仅可预览/下载 XLSX，不能重新绘制波形。');
    return;
  }
  if (!ds || !ds.csvRows || !ds.csvRows.length) {
    alert('对应的原始 CSV 数据已不可用（可能已重新上传），无法定位绘图。');
    return;
  }
  const ch = String(channel === null || channel === undefined ? '' : channel).trim();
  if (!ch || ch === '-') { alert('该行没有有效的采样通道编号，无法定位。'); return; }

  setActiveDataset(datasetId);
  if (state.csvHeaderRowIndex < 0) {
    const d = detectHeaderRow(state.csvRows);
    ds.csvHeaderRowIndex = d.headerRowIndex;
    ds.csvDataStartRow = d.dataStartRow;
    syncActiveDatasetToState();
  }

  els.csvColSearch.value = ch;
  performColumnSearch();
  state.csvSearchMode = 'channel';
  const matched = state.csvMatchedCols || [];
  if (!matched.length) {
    updateSummary();
    renderPreview();
    alert(`未能在 CSV「${state.fileName}」的表头中找到采样通道「${ch}」对应的列。`);
    els.csvUploadArea && els.csvUploadArea.scrollIntoView({ behavior: 'smooth', block: 'center' });
    return;
  }
  // Prefer the Power column among matched (header ends with _P / contains power)
  const header = state.csvRows[state.csvHeaderRowIndex] || [];
  // Classify matched columns into current / voltage / power categories
  const metricCols = { [METRIC_CURRENT]: [], [METRIC_VOLTAGE]: [], [METRIC_POWER]: [] };
  matched.forEach((c) => {
    const h = String(header[c] || '');
    if (METRIC_REGEX[METRIC_CURRENT].test(h)) metricCols[METRIC_CURRENT].push(c);
    if (METRIC_REGEX[METRIC_VOLTAGE].test(h)) metricCols[METRIC_VOLTAGE].push(c);
    if (METRIC_REGEX[METRIC_POWER].test(h))   metricCols[METRIC_POWER].push(c);
  });
  state.channelMetricCols = metricCols;
  state.channelAllMatchedCols = matched;
  // 每次点击通道时，默认回到“电流”视图
  state.channelMetricType = METRIC_CURRENT;
  // Pick columns based on active metric type (default: current)
  const preferredMetric = state.channelMetricType;
  const preferredCols = metricCols[preferredMetric] || [];
  state.csvChartSelectedCols = preferredCols.slice(0, 6);

  updateSummary();
  updateMatchInfoAndPicker();
  renderPreview();
  if (preferredCols.length) {
    generateChart();
  } else {
    showChartPlaceholder(
      `未找到${METRIC_LABELS[preferredMetric]}数据`,
      `当前通道已匹配到其他原始列，但没有匹配到${METRIC_LABELS[preferredMetric]}列。可点击上方“电压 / 功率”切换查看。`
    );
  }
  setTimeout(() => {
    if (els.chartContainer && !els.chartContainer.classList.contains('hidden')) {
      els.chartContainer.scrollIntoView({ behavior: 'smooth', block: 'center' });
    } else if (els.csvUploadArea) {
      els.csvUploadArea.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }
  }, 120);
}

// ---------- Processed preview (merge + 2-decimal + uniform numeric-col width) ----------

/**
 * Auto-detect default display columns by scanning header rows for known keywords.
 * Returns an array of 0-based column indices, or null if detection fails.
 */
function autoDetectDefaultColumns(rows) {
  if (!rows || rows.length < 2) return null;
  const maxCols = getColCount(rows);
  // Scan up to first 4 rows for headers
  const headerRows = rows.slice(0, Math.min(4, rows.length));
  // Build a text map: for each column, concatenate all header cells into one search string
  const colTexts = [];
  for (let c = 0; c < maxCols; c++) {
    let texts = '';
    for (const row of headerRows) {
      const val = row[c];
      if (val !== null && val !== undefined) texts += ' ' + String(val).trim();
    }
    colTexts.push(texts);
  }
  const matched = new Set();
  for (const rule of AUTO_DETECT_HEADERS) {
    for (let c = 0; c < maxCols; c++) {
      if (matched.has(c)) continue;
      const text = colTexts[c].toLowerCase();
      if (!text) continue;
      let hit = false;
      for (const kw of rule.keywords) {
        if (text.includes(kw.toLowerCase())) { hit = true; break; }
      }
      if (!hit) continue;
      // Check exclude patterns
      if (rule.exclude) {
        let excluded = false;
        for (const ex of rule.exclude) {
          if (text.includes(ex.toLowerCase())) { excluded = true; break; }
        }
        if (excluded) continue;
      }
      matched.add(c);
      break; // one rule matches at most one column
    }
  }
  if (matched.size < 4) return null; // too few matches, fall back
  const result = [...matched].sort((a, b) => a - b);
  return result;
}

function resolveProcessedColIndices(rowsArg) {
  const rows = rowsArg || state.processedRows;
  const maxCols = getColCount(rows.map((r) => r.map((v) => (v === undefined || v === null) ? '' : v)));
  let colIndices = state.processedColIndices;
  if (!colIndices) {
    // Try auto-detect from header keywords
    const autoDetected = autoDetectDefaultColumns(rows);
    colIndices = autoDetected || [0, 1, 2, 3, 12, 13, 14, 15];
  }
  colIndices = colIndices.filter((i) => i < maxCols);
  if (!colIndices.length) {
    colIndices = Array.from({ length: maxCols }, (_, i) => i);
  }
  return colIndices;
}

function buildDisplayMergeMeta(merges, colIndices, rowCount) {
  const displayPos = new Map();
  colIndices.forEach((ci, p) => displayPos.set(ci, p));

  const covered = new Set();
  const mergeAt = new Map();
  for (const m of (merges || [])) {
    if (m.startRow >= rowCount) continue;
    let firstPos = -1;
    let lastPos = -1;
    for (let c = m.startCol; c <= m.endCol; c += 1) {
      if (displayPos.has(c)) {
        const p = displayPos.get(c);
        if (firstPos < 0) firstPos = p;
        lastPos = p;
      }
    }
    if (firstPos < 0) continue;
    let contiguous = true;
    for (let p = firstPos; p <= lastPos; p += 1) {
      const orig = colIndices[p];
      if (orig < m.startCol || orig > m.endCol) {
        contiguous = false;
        break;
      }
    }
    if (!contiguous) continue;

    const colspan = lastPos - firstPos + 1;
    const rowspan = Math.min(m.endRow, rowCount - 1) - m.startRow + 1;
    if (rowspan <= 0) continue;

    const anchorKey = `${m.startRow}_${firstPos}`;
    mergeAt.set(anchorKey, { rowspan, colspan });
    for (let r = m.startRow; r < m.startRow + rowspan; r += 1) {
      for (let p = firstPos; p <= lastPos; p += 1) {
        if (r === m.startRow && p === firstPos) continue;
        covered.add(`${r}_${p}`);
      }
    }
  }

  return { covered, mergeAt };
}

function appendProcessedSectionRows(targetEl, rows, startRow, endRow, colIndices, numericMap, mergeMeta, options = {}) {
  const { header = false, tableType = 'processed', snapId = '', diffSet = null, powerCol = -1, channelAtMax = '', maxRow = -1, valueColSet = null, channelCol = CHANNEL_COL } = options;
  for (let rIdx = startRow; rIdx < endRow; rIdx += 1) {
    const row = rows[rIdx] || [];
    const tr = document.createElement('tr');
    for (let pos = 0; pos < colIndices.length; pos += 1) {
      const key = `${rIdx}_${pos}`;
      if (mergeMeta.covered.has(key)) continue;
      const ci = colIndices[pos];
      const cell = document.createElement(header ? 'th' : 'td');
      const merge = mergeMeta.mergeAt.get(key);
      if (merge) {
        if (merge.rowspan > 1) cell.rowSpan = merge.rowspan;
        if (merge.colspan > 1) cell.colSpan = merge.colspan;
      }
      cell.dataset.resizeCol = String(ci);
      if (numericMap.get(ci)) cell.classList.add('numeric-col');
      if (isProcessedCenteredMetricCol(ci)) cell.classList.add('num-center');
      // Value columns (Vavg/Iavg/Pavg) should display full content without truncation
      if (valueColSet && valueColSet.has(ci)) cell.classList.add('value-col-full');
      /* sticky-m-col removed — was causing ghost display bug with merged cells */
      if (header) cell.classList.add('sticky-head');

      const val = ci < row.length ? normalizeCellValue(row[ci]) : '';
      const displayText = formatNumeric2(val);

      if (header) {
        cell.innerHTML = buildTruncateHeaderHtml(indexToColLetter(ci), ci, displayText);
      } else {
        cell.textContent = displayText;
        cell.title = displayText;
      }

      const channelText = String(val === null || val === undefined ? '' : val).trim();
      if (!header && tableType === 'processed' && ci === channelCol && !merge && channelText && channelText !== '-') {
        cell.classList.add('qepm-clickable');
        cell.title = `${channelText}（点击定位 CSV 原始数据对应通道并绘制波形）`;
        cell.addEventListener('click', () => locateChannelInCsvAndChart(state.activeDatasetId, channelText));
      }

      if (!header && tableType === 'snapshot') {
        if (diffSet && diffSet.has(`${rIdx}_${ci}`)) cell.classList.add('compare-diff');
        if (channelAtMax && channelAtMax !== '-' && rIdx === maxRow) {
          if (ci === powerCol) {
            cell.classList.add('compare-max', 'clickable-power');
            cell.dataset.action = 'chart-channel';
            cell.dataset.snapid = snapId;
            cell.dataset.channel = channelAtMax;
            cell.title = '该组 Power 最大，点击在 CSV 中定位通道并绘图';
          } else if (ci === channelCol) {
            cell.classList.add('channel-highlight', 'clickable-power');
            cell.dataset.action = 'chart-channel';
            cell.dataset.snapid = snapId;
            cell.dataset.channel = channelAtMax;
            cell.title = '采样通道，点击在 CSV 中定位并绘图';
          }
        }
      }

      tr.appendChild(cell);
    }
    targetEl.appendChild(tr);
  }
}

function buildPreviewMatchBannerHtml(match) {
  if (!match) return '';
  const templateCount = Number(match.templateChannels) || 0;
  const matched = Number(match.matchedChannels) || 0;
  const csvCount = Number(match.csvChannels) || 0;
  const missing = Math.max(0, Number(match.missingChannels) || (templateCount - matched));
  const extra = Math.max(0, Number(match.extraCsvChannels) || 0);
  if (!templateCount && !csvCount) return '';
  const headerNote = match.headerDetected === false
    ? '（未在 CSV 前 12 行识别到带「通道名_V / _I / _P」后缀的 QEPM 表头）'
    : '';
  if (matched === 0) {
    return '<div class="rounded-xl border border-amber-300 bg-amber-50 px-3 py-2 text-xs leading-relaxed text-amber-900">'
      + '⚠️ <b>模板通道未匹配到任何测试数据</b>：已匹配 0 / ' + templateCount + ' 个模板通道' + escapeHtml(headerNote) + '。'
      + '请检查上传的 CSV 是否为 QEPM 原始数据（表头需包含「通道名_V / _I / _P」列，且通道名与模板一致）。'
      + '当前预览中 Vavg / Iavg / Pavg 均按 0 处理，请勿直接用于分析。</div>';
  }
  if (missing > 0 || extra > 0) {
    const parts = [];
    if (missing > 0) parts.push(missing + ' 个模板通道在 CSV 中无对应数据（按 0 处理）');
    if (extra > 0) parts.push('CSV 中有 ' + extra + ' 个通道不在模板内（已忽略）');
    const samples = (match.missingSamples || []).slice(0, 3).filter(Boolean);
    const sampleText = samples.length ? '，例如：' + escapeHtml(samples.join('、')) : '';
    return '<div class="rounded-xl border border-sky-200 bg-sky-50 px-3 py-2 text-xs leading-relaxed text-sky-900">'
      + 'ℹ️ 已匹配 <b>' + matched + ' / ' + templateCount + '</b> 个模板通道：' + escapeHtml(parts.join('；')) + sampleText + '。</div>';
  }
  return '<div class="rounded-xl border border-emerald-200 bg-emerald-50 px-3 py-2 text-xs leading-relaxed text-emerald-900">'
    + '✅ 已匹配全部 <b>' + matched + ' / ' + templateCount + '</b> 个模板通道'
    + (extra > 0 ? '；CSV 中另有 ' + extra + ' 个通道不在模板内（已忽略）' : '') + '。</div>';
}

function renderProcessedMatchBanner(showDs) {
  const box = els.processedMatchBanner;
  if (!box) return;
  const html = showDs ? buildPreviewMatchBannerHtml(showDs.previewMatch) : '';
  box.innerHTML = html;
  box.classList.toggle('hidden', !html);
}

function renderProcessedPreview() {
  const headEl = els.processedHead;
  const bodyEl = els.processedBody;
  headEl.innerHTML = '';
  bodyEl.innerHTML = '';

  // Render the dataset selection panel (self-select preview / compare)
  renderDatasetSelectPanel();

  // All processed datasets, then apply the user's preview selection (hidden set)
  const allProcessedDs = state.datasets.filter((d) => d.processedRows && d.processedRows.length);
  const processedDs = allProcessedDs.filter((d) => !state.previewHiddenIds.has(d.id));

  // Detect multi-project scenario among the SELECTED datasets: if two or more
  // selected datasets belong to different projects, render the split panel.
  const projGroups = groupDatasetsByProject(processedDs);
  const isMultiProject = projGroups.length >= 2;

  if (isMultiProject) {
    // Hide single-table wrapper, show split container
    if (els.processedSingleWrap) els.processedSingleWrap.classList.add('hidden');
    if (els.processedSplitContainer) els.processedSplitContainer.classList.remove('hidden');
    renderProcessedMatchBanner(null);
    renderSplitProcessedPreview(projGroups);
    return;
  }

  // Single-project (or single dataset) mode
  if (els.processedSingleWrap) els.processedSingleWrap.classList.remove('hidden');
  if (els.processedSplitContainer) {
    els.processedSplitContainer.classList.add('hidden');
    els.processedSplitContainer.innerHTML = '';
  }

  // Nothing selected to preview
  if (!processedDs.length) {
    renderProcessedMatchBanner(null);
    return;
  }

  // Pick which dataset to show: prefer the globally active one when it is
  // among the selected datasets, otherwise the first selected dataset.
  const showDs = processedDs.find((d) => d.id === state.activeDatasetId) || processedDs[0];
  renderProcessedMatchBanner(showDs);
  const rows = showDs.processedRows;
  if (!rows || !rows.length) return;

  const colIndices = resolveProcessedColIndicesForRows(rows);

  // Sync the column range input to reflect auto-detected or current columns
  if (!state.processedColIndices && els.processedColRange) {
    const expr = colIndices.map((i) => indexToColLetter(i)).join(',');
    els.processedColRange.value = expr;
  }

  // Detect value columns (Vavg/Iavg/Pavg) that should NOT be truncated
  const valueColSet = detectValueColumns(rows, colIndices);

  const valueCols = colIndices.filter((ci) => ci >= COMPARE_COMMON_END);
  const stickyProbeCol = valueCols.length ? detectPowerCol(rows, valueCols) : (colIndices[colIndices.length - 1] || 0);
  const headerRowCount = Math.max(1, getProcessedDataStart(rows, stickyProbeCol));
  const dataRows = rows.slice(headerRowCount);
  const numericMap = computeNumericColumnMap(dataRows, colIndices);
  const mergeMeta = buildDisplayMergeMeta(showDs.processedMerges || [], colIndices, rows.length);

  // Detect the channel column dynamically
  const channelCol = detectChannelCol(rows);

  appendProcessedSectionRows(headEl, rows, 0, headerRowCount, colIndices, numericMap, mergeMeta, { header: true, tableType: 'processed', valueColSet, channelCol });
  appendProcessedSectionRows(bodyEl, rows, headerRowCount, rows.length, colIndices, numericMap, mergeMeta, { tableType: 'processed', valueColSet, channelCol });
  initResizableTables();
  applyStickyColumns(document);
}

/**
 * Renders the dataset selection panel that lets the user self-select which
 * datasets appear in the preview and which are included in the comparison.
 * Only shown when there are 2+ processed datasets.
 */
function renderDatasetSelectPanel() {
  const panel = els.datasetSelectPanel;
  if (!panel) return;
  const processedDs = state.datasets.filter((d) => d.processedRows && d.processedRows.length);
  if (processedDs.length < 2) {
    panel.classList.add('hidden');
    panel.innerHTML = '';
    return;
  }
  panel.classList.remove('hidden');
  panel.className = 'mt-3 ds-sel-panel';

  // Membership map: datasetId -> Set(groupId) for quick lookup
  const membership = new Map();
  state.compareGroups.forEach((g) => {
    g.snapshots.forEach((s) => {
      if (!membership.has(s.datasetId)) membership.set(s.datasetId, new Set());
      membership.get(s.datasetId).add(g.id);
    });
  });

  const rowsHtml = processedDs.map((d) => {
    const idx = state.datasets.indexOf(d);
    const color = DS_COLORS[idx % DS_COLORS.length];
    const inPreview = !state.previewHiddenIds.has(d.id);
    const memberSet = membership.get(d.id) || new Set();
    const chipsHtml = state.compareGroups.map((g, gi) => {
      const active = memberSet.has(g.id);
      return `<button type="button" class="ds-sel-gchip${active ? ' active' : ''}" data-action="toggle-group-member" data-ds-id="${escapeHtml(d.id)}" data-group-id="${escapeHtml(g.id)}" title="${active ? '点击移出' : '点击加入'}「${escapeHtml(g.name)}」">${escapeHtml(g.name)}</button>`;
    }).join('');
    const chipsWrap = state.compareGroups.length
      ? `<div class="ds-sel-gchips">${chipsHtml}</div>`
      : '<span class="ds-sel-gempty">暂无对比组</span>';
    return `<div class="ds-sel-row">
      <span class="ds-sel-badge" style="background:${color}">#${idx + 1}</span>
      <span class="ds-sel-name" title="${escapeHtml(d.fileName)}">${escapeHtml(d.fileName)}</span>
      <span class="ds-sel-proj" title="${escapeHtml(d.projectName || '未指定项目')}">${escapeHtml(d.projectName || '未指定项目')}</span>
      <label class="ds-sel-check"><input type="checkbox" data-action="toggle-preview" data-ds-id="${escapeHtml(d.id)}" ${inPreview ? 'checked' : ''}/> 预览</label>
      <span class="ds-sel-cmp-label">加入对比组：</span>
      ${chipsWrap}
    </div>`;
  }).join('');

  panel.innerHTML = `
    <div class="ds-sel-head">
      <span class="ds-sel-title">数据组选择</span>
      <span class="ds-sel-hint">勾选"预览"控制上方展示；点击组标签把该数据集加入/移出对比组（每组最多 ${COMPARE_MAX} 份，一个数据集可加入多个组）</span>
      <div class="ds-sel-quick">
        <button type="button" class="ds-sel-qbtn" data-action="preview-all">全选预览</button>
        <button type="button" class="ds-sel-qbtn" data-action="preview-none">清空预览</button>
        <button type="button" class="ds-sel-qbtn" data-action="add-group">➕ 新建对比组</button>
        <button type="button" class="ds-sel-qbtn" data-action="compare-all">全部加入对比组 1</button>
        <button type="button" class="ds-sel-qbtn" data-action="compare-none">清空对比组 1</button>
      </div>
    </div>
    <div class="ds-sel-list">${rowsHtml}</div>
  `;
}

/**
 * Toggle whether a dataset is shown in the result preview.
 */
function togglePreviewSelect(dsId, shouldShow) {
  if (shouldShow) state.previewHiddenIds.delete(dsId);
  else state.previewHiddenIds.add(dsId);
  renderProcessedPreview();
}

/**
 * Toggle a dataset's membership in a specific compare group.
 */
function toggleCompareGroupMembership(dsId, groupId) {
  const ds = state.datasets.find((d) => d.id === dsId);
  const group = getCompareGroup(groupId);
  if (!ds || !group) return;
  const existing = group.snapshots.find((s) => s.datasetId === dsId);
  if (existing) {
    group.snapshots = group.snapshots.filter((s) => s.datasetId !== dsId);
  } else {
    if (group.snapshots.length >= COMPARE_MAX) {
      alert(`「${group.name}」最多同时对比 ${COMPARE_MAX} 份，请先移除一份。`);
      renderDatasetSelectPanel(); // revert
      return;
    }
    group.snapshots.push(makeSnapshotFromDataset(ds));
  }
  renderCompareArea();
  renderDatasetSelectPanel();
  syncPreviewSectionVisibility();
}

/**
 * Group datasets by projectId. Datasets missing a projectId are grouped under
 * a synthetic '__unassigned__' key (should be rare — datasets always inherit
 * the global default at upload time).
 * Returns: [{ projectId, projectName, colorIdx, datasets: [] }]
 */
function groupDatasetsByProject(datasets) {
  const orderMap = new Map(); // projectId -> group
  const projectOrder = [];
  datasets.forEach((d) => {
    const pid = d.projectId || '__unassigned__';
    if (!orderMap.has(pid)) {
      orderMap.set(pid, {
        projectId: pid,
        projectName: d.projectName || (pid === '__unassigned__' ? '未指定项目' : pid),
        colorIdx: projectOrder.length,
        datasets: [],
      });
      projectOrder.push(pid);
    }
    orderMap.get(pid).datasets.push(d);
  });
  return projectOrder.map((pid) => orderMap.get(pid));
}

/**
 * Ensure state.projectActiveDsIds has a valid entry for each project group.
 * If missing or the pointed dataset was removed, default to the group's first
 * dataset. Prefer the globally active dataset when it belongs to the group.
 */
function ensureProjectActiveDsIds(projGroups) {
  const nextMap = {};
  projGroups.forEach((g) => {
    const prevId = state.projectActiveDsIds[g.projectId];
    const found = prevId && g.datasets.find((d) => d.id === prevId);
    if (found) {
      nextMap[g.projectId] = prevId;
    } else if (g.datasets.find((d) => d.id === state.activeDatasetId)) {
      nextMap[g.projectId] = state.activeDatasetId;
    } else {
      nextMap[g.projectId] = g.datasets[0].id;
    }
  });
  state.projectActiveDsIds = nextMap;
}

/**
 * Render the multi-project split preview into #processedSplitContainer.
 * Each project group gets a column. When a project group has multiple
 * datasets, a per-column tab strip allows switching between them.
 */
function renderSplitProcessedPreview(projGroups) {
  const container = els.processedSplitContainer;
  if (!container) return;
  ensureProjectActiveDsIds(projGroups);

  const nCols = Math.min(projGroups.length, 4);
  container.className = `mt-3 proj-split-grid cols-${nCols}`;
  container.innerHTML = '';

  projGroups.forEach((group) => {
    const activeDsId = state.projectActiveDsIds[group.projectId];
    const activeDs = group.datasets.find((d) => d.id === activeDsId) || group.datasets[0];
    const color = DS_COLORS[group.colorIdx % DS_COLORS.length];

    const col = document.createElement('div');
    col.className = 'proj-split-col';

    // Header
    const head = document.createElement('div');
    head.className = 'proj-split-head';
    head.innerHTML = `
      <span class="proj-split-title" title="${escapeHtml(group.projectName)}">
        <span class="proj-dot" style="background:${color}"></span>
        <span>${escapeHtml(group.projectName)}</span>
      </span>
      <span class="proj-split-meta">${group.datasets.length} 组数据</span>
    `;
    col.appendChild(head);

    // Per-project dataset tabs (only when >1 dataset in this project)
    if (group.datasets.length > 1) {
      const tabs = document.createElement('div');
      tabs.className = 'proj-split-tabs';
      tabs.innerHTML = group.datasets.map((d, i) => {
        const active = d.id === activeDs.id;
        return `<div class="ds-tab ${active ? 'ds-tab-active' : ''}" data-action="pick-split-ds"
          data-project-id="${escapeHtml(group.projectId)}" data-ds-id="${escapeHtml(d.id)}"
          title="${escapeHtml(d.fileName)}">
          <span class="ds-dot" style="background:${color}"></span>
          <span class="ds-name">${escapeHtml(d.fileName)}</span>
        </div>`;
      }).join('');
      col.appendChild(tabs);
    }

    // Body — one table per column
    const body = document.createElement('div');
    body.className = 'proj-split-body tight-scroll';
    const table = document.createElement('table');
    table.className = 'text-xs processed-table preview-table compact-table numeric-uniform resizable-table';
    const thead = document.createElement('thead');
    thead.className = 'sticky top-0 bg-indigo-50 text-slate-700';
    const tbody = document.createElement('tbody');
    tbody.className = 'divide-y divide-slate-100';
    table.appendChild(thead);
    table.appendChild(tbody);
    body.appendChild(table);
    col.appendChild(body);

    // Render the active dataset's processed data into this column
    renderProcessedIntoTable(activeDs, thead, tbody);

    container.appendChild(col);
  });

  // Initialize resizers for all inner tables + sticky heads
  initResizableTables(container);
  applyStickyColumns(container);
}

/**
 * Renders a single dataset's processed rows into the given thead/tbody
 * elements. Shared logic extracted so both single-view and split-view can use
 * the same rendering path.
 */
function renderProcessedIntoTable(ds, headEl, bodyEl) {
  headEl.innerHTML = '';
  bodyEl.innerHTML = '';
  const rows = ds.processedRows || [];
  if (!rows.length) return;

  const colIndices = resolveProcessedColIndicesForRows(rows);
  const valueColSet = detectValueColumns(rows, colIndices);
  const valueCols = colIndices.filter((ci) => ci >= COMPARE_COMMON_END);
  const stickyProbeCol = valueCols.length ? detectPowerCol(rows, valueCols) : (colIndices[colIndices.length - 1] || 0);
  const headerRowCount = Math.max(1, getProcessedDataStart(rows, stickyProbeCol));
  const dataRows = rows.slice(headerRowCount);
  const numericMap = computeNumericColumnMap(dataRows, colIndices);
  const mergeMeta = buildDisplayMergeMeta(ds.processedMerges || [], colIndices, rows.length);
  const channelCol = detectChannelCol(rows);

  appendProcessedSectionRows(headEl, rows, 0, headerRowCount, colIndices, numericMap, mergeMeta, { header: true, tableType: 'processed', valueColSet, channelCol });
  appendProcessedSectionRows(bodyEl, rows, headerRowCount, rows.length, colIndices, numericMap, mergeMeta, { tableType: 'processed', valueColSet, channelCol });
}

/**
 * Resolve column indices for a given rows array (independent of state).
 * Falls back to auto-detected default columns if no explicit user filter.
 */
function resolveProcessedColIndicesForRows(rows) {
  if (state.processedColIndices && state.processedColIndices.length) {
    return state.processedColIndices.slice();
  }
  return autoDetectDefaultColumns(rows);
}

/**
 * Detect which columns in colIndices are "value" columns (Vavg/Iavg/Pavg) based on header keywords.
 */
function detectValueColumns(rows, colIndices) {
  const result = new Set();
  const headerRows = rows.slice(0, Math.min(4, rows.length));
  for (const ci of colIndices) {
    let text = '';
    for (const row of headerRows) {
      const v = row[ci];
      if (v !== null && v !== undefined) text += ' ' + String(v).trim();
    }
    const lower = text.toLowerCase();
    for (const kw of VALUE_COL_KEYWORDS) {
      if (lower.includes(kw)) { result.add(ci); break; }
    }
  }
  return result;
}

/**
 * Detect the "采样通道编号(QEPM)" column index from processed data headers.
 * Returns the detected index or falls back to CHANNEL_COL constant.
 */
function detectChannelCol(rows) {
  if (!rows || rows.length < 2) return CHANNEL_COL;
  const maxCols = getColCount(rows);
  const headerRows = rows.slice(0, Math.min(4, rows.length));
  const channelKeywords = ['采样通道编号', 'qepm', '通道编号'];
  for (let c = 0; c < maxCols; c++) {
    let text = '';
    for (const row of headerRows) {
      const v = row[c];
      if (v !== null && v !== undefined) text += ' ' + String(v).trim();
    }
    const lower = text.toLowerCase();
    for (const kw of channelKeywords) {
      if (lower.includes(kw)) return c;
    }
  }
  return CHANNEL_COL;
}

/**
 * Detect the Vavg column index from processed data headers.
 * Keywords (case-insensitive, spaces ignored): vavg, v_avg, v avg, vavg(v).
 * Returns -1 when not found.
 */
function detectVavgCol(rows) {
  if (!rows || !rows.length) return -1;
  const maxCols = getColCount(rows);
  const headerRows = rows.slice(0, Math.min(4, rows.length));
  const keywords = ['vavg', 'v_avg', 'v avg', 'vavg(v)'];
  const normalizedKeywords = keywords.map((kw) => kw.toLowerCase().replace(/\s+/g, ''));
  for (let c = 0; c < maxCols; c++) {
    let text = '';
    for (const row of headerRows) {
      const v = row[c];
      if (v !== null && v !== undefined) text += ' ' + String(v).trim();
    }
    const lower = text.toLowerCase().replace(/\s+/g, '');
    for (const nk of normalizedKeywords) {
      if (lower.includes(nk)) return c;
    }
  }
  return -1;
}

/**
 * Get the channel column index for current processed data.
 */
function getChannelCol() {
  return detectChannelCol(state.processedRows);
}

function renderPreview() {
  renderCsvPreview();
  renderProcessedPreview();
  renderCompareArea();
}

// When the active project changes, all datasets' processed results become stale.
// Note: per-file project associations (projectId/projectName) are intentionally
// preserved here — they are user-controlled assignments, not derived output.
function resetAllProcessed() {
  state.datasets.forEach((d) => {
    d.processedRows = [];
    d.processedMerges = [];
    d.workbookBlob = null;
  });
  syncActiveDatasetToState();
}

// Backward-compatible "set all" shortcut: applies the given project as the
// default to every dataset that does not yet have its own project assigned.
// Datasets that already carry an explicit per-file project are left untouched.
function applyDefaultProjectToDatasets(record) {
  if (!record) return;
  state.datasets.forEach((d) => {
    if (!d.projectId) {
      d.projectId = record.id;
      d.projectName = record.name;
    }
  });
}

// Handles a change on a per-file project dropdown in the uploaded file list.
function handleDatasetProjectChange(dsId, projectId) {
  const ds = state.datasets.find((d) => d.id === dsId);
  if (!ds) return;
  if (projectId) {
    const item = state.templateItems.find((x) => x.id === projectId);
    ds.projectId = projectId;
    ds.projectName = item ? item.name : (ds.projectName || '未命名项目');
  } else if (state.activeProject) {
    // Empty selection falls back to the global default project.
    ds.projectId = state.activeProject.id;
    ds.projectName = state.activeProject.name;
  } else {
    ds.projectId = null;
    ds.projectName = null;
  }
  // The project changed, so any previously generated result for this file is stale.
  ds.processedRows = [];
  ds.processedMerges = [];
  ds.workbookBlob = null;
  if (ds.id === state.activeDatasetId) syncActiveDatasetToState();
  updateSummary();
  renderPreview();
}

// ---------- Feature page navigation（左侧栏 + hash 路由） ----------
// 每个功能页对应一个 hash 路由：支持刷新停留、直达链接与浏览器前进 / 后退。
// 左侧栏导航按钮仍使用 data-feature-target="<页面 id>"，点击后走 openFeaturePage。
const FEATURE_PAGE_ROUTES = {
  devicePowerDbPage: 'device-db',
  projectTemplatePage: 'breakdown-template',
  comparisonAnalysisPage: 'breakdown-compare',
  dataExportPage: 'breakdown-export',
  enduranceStatusPage: 'endurance-status',
  enduranceEstimatePage: 'endurance-estimate',
};
const FEATURE_ROUTE_PAGES = Object.keys(FEATURE_PAGE_ROUTES).reduce((map, pageId) => {
  map[FEATURE_PAGE_ROUTES[pageId]] = pageId;
  return map;
}, {});
const FEATURE_BREAKDOWN_PAGES = ['projectTemplatePage', 'comparisonAnalysisPage', 'dataExportPage'];
const FEATURE_DEFAULT_PAGE = 'devicePowerDbPage';
const FEATURE_LAST_PAGE_KEY = 'power_analysis_last_feature_page_v1';
const FEATURE_SIDEBAR_GROUP_KEY = 'power_analysis_sidebar_group_collapsed_v1';
const FEATURE_SIDEBAR_DPDB_KEY = 'power_analysis_db_group_collapsed_v1';
const FEATURE_LAST_DPDB_KEY = 'power_analysis_last_dpdb_category_v1';
let featureCurrentPageId = null;

function buildFeatureHash(pageId, dpdbChildId) {
  if (pageId === 'devicePowerDbPage' && dpdbChildId) {
    return '#/' + FEATURE_PAGE_ROUTES[pageId] + '/' + encodeURIComponent(dpdbChildId);
  }
  return '#/' + FEATURE_PAGE_ROUTES[pageId];
}

// 解析当前 hash：支持 #/device-db/<二级分类 id> 直达器件分类数据页。
function parseFeatureRoute(rawHash) {
  const raw = String(rawHash === undefined ? (window.location.hash || '') : rawHash).replace(/^#\/?/, '');
  if (!raw) return null;
  const slashIndex = raw.indexOf('/');
  const base = slashIndex === -1 ? raw : raw.slice(0, slashIndex);
  const rest = slashIndex === -1 ? '' : raw.slice(slashIndex + 1);
  const pageId = FEATURE_ROUTE_PAGES[base];
  if (!pageId) return null;
  let dpdbChildId = null;
  if (pageId === 'devicePowerDbPage' && rest) {
    const first = rest.split('/').filter(Boolean)[0] || '';
    try { dpdbChildId = decodeURIComponent(first); } catch (error) { dpdbChildId = first; }
    if (!dpdbChildId) dpdbChildId = null;
  }
  return { pageId, dpdbChildId };
}

function getDpdbBridge() {
  return (window.__powerDpdb && typeof window.__powerDpdb === 'object') ? window.__powerDpdb : null;
}

function readLastDpdbCategory() {
  try {
    return localStorage.getItem(FEATURE_LAST_DPDB_KEY) || null;
  } catch (error) {
    return null;
  }
}

function isKnownDpdbCategory(id) {
  const bridge = getDpdbBridge();
  return Boolean(id && bridge && typeof bridge.hasCategory === 'function' && bridge.hasCategory(id));
}

function readLastFeaturePage() {
  try {
    const saved = localStorage.getItem(FEATURE_LAST_PAGE_KEY);
    return saved && FEATURE_PAGE_ROUTES[saved] ? saved : null;
  } catch (error) {
    return null;
  }
}

function updateSidebarAvatar() {
  const nameEl = document.getElementById('currentUserEmail');
  const avatar = document.getElementById('sidebarAvatar');
  if (!nameEl || !avatar) return;
  const name = String(nameEl.textContent || '').trim();
  avatar.textContent = name ? Array.from(name)[0].toUpperCase() : '·';
}

function closeSidebarOverlay() {
  document.body.classList.remove('sidebar-open');
  const menuBtn = document.getElementById('sidebarMenuBtn');
  if (menuBtn) menuBtn.setAttribute('aria-expanded', 'false');
}

function openSidebarOverlay() {
  document.body.classList.add('sidebar-open');
  const menuBtn = document.getElementById('sidebarMenuBtn');
  if (menuBtn) menuBtn.setAttribute('aria-expanded', 'true');
}

function setSidebarGroupCollapsed(collapsed, persist) {
  const group = document.getElementById('sidebarBreakdownGroup');
  const toggle = document.getElementById('sidebarGroupToggle');
  if (!group || !toggle) return;
  group.classList.toggle('collapsed', collapsed);
  toggle.setAttribute('aria-expanded', String(!collapsed));
  if (persist) {
    try { localStorage.setItem(FEATURE_SIDEBAR_GROUP_KEY, collapsed ? '1' : '0'); } catch (error) { /* 忽略本地存储不可用 */ }
  }
}

function setSidebarDpdbGroupCollapsed(collapsed, persist) {
  const group = document.getElementById('sidebarDpdbGroup');
  const toggle = document.getElementById('sidebarDpdbToggle');
  if (!group || !toggle) return;
  group.classList.toggle('collapsed', collapsed);
  toggle.setAttribute('aria-expanded', String(!collapsed));
  if (persist) {
    try { localStorage.setItem(FEATURE_SIDEBAR_DPDB_KEY, collapsed ? '1' : '0'); } catch (error) { /* 忽略本地存储不可用 */ }
  }
}

function isSidebarDpdbGroupCollapsed() {
  try {
    return localStorage.getItem(FEATURE_SIDEBAR_DPDB_KEY) === '1';
  } catch (error) {
    return false;
  }
}

function updateSidebarActiveState(pageId) {
  const sidebar = document.getElementById('appSidebar');
  if (!sidebar) return;
  sidebar.querySelectorAll('[data-feature-target]').forEach((item) => {
    const active = item.dataset.featureTarget === pageId;
    item.classList.toggle('is-active', active);
    if (active) item.setAttribute('aria-current', 'page');
    else item.removeAttribute('aria-current');
  });
  const inGroup = FEATURE_BREAKDOWN_PAGES.indexOf(pageId) !== -1;
  const group = document.getElementById('sidebarBreakdownGroup');
  if (group) group.classList.toggle('has-active', inGroup);
  // 选中拆解分析的子页面时自动展开分组（并记住展开）
  if (inGroup) setSidebarGroupCollapsed(false, true);

  // 器件功耗数据库分组（子分类由树内部标选中态）；页面激活时给分组标题高亮
  const onDbPage = pageId === 'devicePowerDbPage';
  const dbToggle = document.getElementById('sidebarDpdbToggle');
  const dbGroup = document.getElementById('sidebarDpdbGroup');
  if (dbToggle) dbToggle.classList.toggle('is-active', onDbPage);
  if (dbGroup) dbGroup.classList.toggle('has-active', onDbPage);
}

function setGuideDrawerOpen(open) {
  const drawer = document.getElementById('guideDrawer');
  const backdrop = document.getElementById('guideDrawerBackdrop');
  const trigger = document.getElementById('sidebarGuideBtn');
  if (!drawer || !backdrop) return;
  if (open) closeSidebarOverlay();
  drawer.classList.toggle('is-open', open);
  backdrop.classList.toggle('is-open', open);
  drawer.setAttribute('aria-hidden', String(!open));
  if (trigger) trigger.setAttribute('aria-expanded', String(open));
  if (open) {
    const closeBtn = document.getElementById('guideDrawerClose');
    if (closeBtn) closeBtn.focus({ preventScroll: true });
  } else if (trigger && document.activeElement && drawer.contains(document.activeElement)) {
    trigger.focus({ preventScroll: true });
  }
}

function activateFeaturePage(targetId, options) {
  const target = document.getElementById(targetId);
  if (!target || !target.classList.contains('feature-page')) return false;
  document.querySelectorAll('.feature-page').forEach((page) => page.classList.add('hidden'));
  target.classList.remove('hidden');
  document.body.classList.remove('feature-page-mode');
  featureCurrentPageId = targetId;

  // 器件功耗数据库：二级分类由 hash（#/device-db/<分类 id>）决定显示哪一份数据
  let resolvedDpdbChildId = null;
  const bridge = getDpdbBridge();
  if (bridge) {
    if (targetId === 'devicePowerDbPage') {
      const requestedChildId = options && options.dpdbChildId ? String(options.dpdbChildId) : null;
      if (requestedChildId && typeof bridge.setActiveCategory === 'function' && bridge.setActiveCategory(requestedChildId, { expandAncestor: Boolean(options && options.expandDpdbAncestors) })) {
        resolvedDpdbChildId = requestedChildId;
        // 直达某个二级分类时，若器件库分组没有被手动折叠，确保它是展开的
        if (!isSidebarDpdbGroupCollapsed()) setSidebarDpdbGroupCollapsed(false, false);
      } else {
        if (typeof bridge.clearActiveCategory === 'function') bridge.clearActiveCategory();
        if (requestedChildId) {
          // 分类不存在（可能已被删除）：清掉无效的二级分类 hash，停留在器件库首页
          try { window.history.replaceState(null, '', '#/' + FEATURE_PAGE_ROUTES.devicePowerDbPage); } catch (error) { /* 忽略 */ }
        }
      }
    } else if (typeof bridge.deactivateCategory === 'function') {
      // 离开器件库页时取消侧栏里二级分类的选中高亮，但保留上次查看分类的记忆
      bridge.deactivateCategory();
    }
  }

  updateSidebarActiveState(targetId);
  closeSidebarOverlay();
  if (targetId === 'projectTemplatePage') switchTemplateView('list');
  try { localStorage.setItem(FEATURE_LAST_PAGE_KEY, targetId); } catch (error) { /* 忽略本地存储不可用 */ }
  window.scrollTo(0, 0);
  document.dispatchEvent(new CustomEvent('featurepagechange', { detail: { pageId: targetId, dpdbChildId: resolvedDpdbChildId } }));
  return true;
}

function navigateToDeviceDbCategory(childId) {
  if (!childId) return;
  const targetHash = buildFeatureHash('devicePowerDbPage', childId);
  closeSidebarOverlay();
  if (window.location.hash === targetHash) {
    if (featureCurrentPageId !== 'devicePowerDbPage') activateFeaturePage('devicePowerDbPage', { dpdbChildId: childId });
    else {
      const bridge = getDpdbBridge();
      if (bridge && typeof bridge.setActiveCategory === 'function' && bridge.setActiveCategory(childId, { expandAncestor: true })) {
        document.dispatchEvent(new CustomEvent('featurepagechange', { detail: { pageId: 'devicePowerDbPage', dpdbChildId: childId } }));
      }
    }
    return;
  }
  window.location.hash = targetHash;
}

function getCurrentFeatureHash() {
  let childId = null;
  if (featureCurrentPageId === 'devicePowerDbPage') {
    const bridge = getDpdbBridge();
    if (bridge && typeof bridge.getActiveCategory === 'function') childId = bridge.getActiveCategory();
  }
  return buildFeatureHash(featureCurrentPageId || FEATURE_DEFAULT_PAGE, childId);
}

function navigateToFeaturePage(targetId) {
  if (!FEATURE_PAGE_ROUTES[targetId]) return;
  const targetHash = '#/' + FEATURE_PAGE_ROUTES[targetId];
  closeSidebarOverlay();
  if (window.location.hash === targetHash) {
    if (featureCurrentPageId !== targetId) activateFeaturePage(targetId);
    return;
  }
  window.location.hash = targetHash;
}

function openFeaturePage(targetId) {
  const target = document.getElementById(targetId);
  if (!target || !target.classList.contains('feature-page')) return;
  navigateToFeaturePage(targetId);
}

function initFeatureRouter() {
  let groupCollapsed = false;
  try { groupCollapsed = localStorage.getItem(FEATURE_SIDEBAR_GROUP_KEY) === '1'; } catch (error) { /* 忽略 */ }
  setSidebarGroupCollapsed(groupCollapsed, false);

  const groupToggle = document.getElementById('sidebarGroupToggle');
  if (groupToggle) {
    groupToggle.addEventListener('click', () => {
      const group = document.getElementById('sidebarBreakdownGroup');
      setSidebarGroupCollapsed(!(group && group.classList.contains('collapsed')), true);
    });
  }

  setSidebarDpdbGroupCollapsed(isSidebarDpdbGroupCollapsed(), false);
  const dpdbGroupToggle = document.getElementById('sidebarDpdbToggle');
  if (dpdbGroupToggle) {
    dpdbGroupToggle.addEventListener('click', () => {
      const group = document.getElementById('sidebarDpdbGroup');
      setSidebarDpdbGroupCollapsed(!(group && group.classList.contains('collapsed')), true);
    });
  }

  const menuBtn = document.getElementById('sidebarMenuBtn');
  if (menuBtn) {
    menuBtn.addEventListener('click', () => {
      if (document.body.classList.contains('sidebar-open')) closeSidebarOverlay();
      else openSidebarOverlay();
    });
  }
  const sidebarBackdrop = document.getElementById('sidebarBackdrop');
  if (sidebarBackdrop) sidebarBackdrop.addEventListener('click', closeSidebarOverlay);

  const guideBtn = document.getElementById('sidebarGuideBtn');
  if (guideBtn) {
    guideBtn.addEventListener('click', () => {
      const drawer = document.getElementById('guideDrawer');
      setGuideDrawerOpen(!(drawer && drawer.classList.contains('is-open')));
    });
  }
  const guideClose = document.getElementById('guideDrawerClose');
  if (guideClose) guideClose.addEventListener('click', () => setGuideDrawerOpen(false));
  const guideBackdrop = document.getElementById('guideDrawerBackdrop');
  if (guideBackdrop) guideBackdrop.addEventListener('click', () => setGuideDrawerOpen(false));

  document.addEventListener('keydown', (event) => {
    if (event.key !== 'Escape') return;
    const drawer = document.getElementById('guideDrawer');
    if (drawer && drawer.classList.contains('is-open')) { setGuideDrawerOpen(false); return; }
    closeSidebarOverlay();
  });
  window.addEventListener('resize', () => {
    if (window.innerWidth > 1024) closeSidebarOverlay();
  });

  updateSidebarAvatar();
  window.addEventListener('power-auth-change', updateSidebarAvatar);

  // 初始路由：hash 优先（含 #/device-db/<二级分类 id> 直达）→ 上次停留页面（含上次分类）→ 器件功耗数据库
  let initialRoute = parseFeatureRoute();
  if (!initialRoute) {
    const savedPage = readLastFeaturePage() || FEATURE_DEFAULT_PAGE;
    const lastDpdb = savedPage === 'devicePowerDbPage' ? readLastDpdbCategory() : null;
    const savedDpdbChild = isKnownDpdbCategory(lastDpdb) ? lastDpdb : null;
    initialRoute = { pageId: savedPage, dpdbChildId: savedDpdbChild };
    const fallbackHash = buildFeatureHash(savedPage, savedDpdbChild);
    if (window.location.hash !== fallbackHash) {
      try { window.history.replaceState(null, '', fallbackHash); } catch (error) { window.location.hash = fallbackHash; }
    }
  }
  activateFeaturePage(initialRoute.pageId, { dpdbChildId: initialRoute.dpdbChildId });

  window.addEventListener('hashchange', () => {
    const route = parseFeatureRoute();
    if (!route) {
      try { window.history.replaceState(null, '', getCurrentFeatureHash()); } catch (error) { /* 忽略 */ }
      return;
    }
    activateFeaturePage(route.pageId, { dpdbChildId: route.dpdbChildId, expandDpdbAncestors: true });
  });
}

// 「功能待开发」轻提示：不打断操作，2.4s 后自动消失
let comingSoonToastTimer = null;
function showComingSoonToast(message) {
  let toast = document.getElementById('comingSoonToast');
  if (!toast) {
    toast = document.createElement('div');
    toast.id = 'comingSoonToast';
    toast.className = 'coming-soon-toast';
    document.body.appendChild(toast);
  }
  toast.innerHTML = '<span class="material-symbols-outlined">construction</span>'
    + '<span>' + escapeHtml(message) + '</span>';
  toast.classList.add('is-visible');
  clearTimeout(comingSoonToastTimer);
  comingSoonToastTimer = setTimeout(() => toast.classList.remove('is-visible'), 2400);
}

// ---------- Data breakdown template builder ----------
function setTemplateBuilderStatus(text, tone = 'default') {
  if (!els.templateBuilderStatus) return;
  els.templateBuilderStatus.textContent = text;
  els.templateBuilderStatus.classList.toggle('status-success', tone === 'success');
  els.templateBuilderStatus.classList.toggle('status-error', tone === 'error');
}

function templateBuilderColumnName(index) {
  let n = index + 1;
  let label = '';
  while (n > 0) {
    n -= 1;
    label = String.fromCharCode(65 + (n % 26)) + label;
    n = Math.floor(n / 26);
  }
  return label;
}

function normalizeTemplateBuilderRows(rows) {
  if (!Array.isArray(rows)) return [];
  return rows.slice(0, TEMPLATE_BUILDER_MAX_ROWS).map((row) => {
    const values = Array.isArray(row) ? row.slice(0, TEMPLATE_BUILDER_COLUMN_COUNT) : [];
    while (values.length < TEMPLATE_BUILDER_COLUMN_COUNT) values.push('');
    return values.map((value) => value === null || value === undefined ? '' : String(value));
  });
}

function renderTemplateBuilder() {
  if (!els.templateBuilderHead || !els.templateBuilderBody) return;
  const rows = state.templateBuilder.rows;
  els.templateBuilderHead.innerHTML = '<th scope="col">行</th>' + Array.from(
    { length: TEMPLATE_BUILDER_COLUMN_COUNT },
    (_, col) => `<th scope="col">${templateBuilderColumnName(col)}</th>`
  ).join('');
  els.templateBuilderBody.innerHTML = rows.map((row, rowIndex) => `
    <tr>
      <td>
        <button class="template-builder-delete-row" type="button" data-builder-action="delete-row" data-row="${rowIndex}" title="删除第 ${rowIndex + TEMPLATE_BUILDER_START_ROW} 行" ${rowIndex === 0 ? 'disabled' : ''}>
          <span class="material-symbols-outlined text-sm">${rowIndex === 0 ? 'lock' : 'delete'}</span>
        </button>
      </td>
      ${row.map((value, colIndex) => `<td><input class="template-builder-cell" data-row="${rowIndex}" data-col="${colIndex}" value="${escapeHtml(value)}" aria-label="${templateBuilderColumnName(colIndex)}${rowIndex + TEMPLATE_BUILDER_START_ROW}" /></td>`).join('')}
    </tr>
  `).join('');
  if (els.templateBuilderProjectName) els.templateBuilderProjectName.value = state.templateBuilder.projectName;
  if (els.templateBuilderSummary) {
    els.templateBuilderSummary.textContent = `当前 ${rows.length} 行 × ${TEMPLATE_BUILDER_COLUMN_COUNT} 列 · 对应 Excel 第 ${TEMPLATE_BUILDER_START_ROW}-${Math.max(TEMPLATE_BUILDER_START_ROW, rows.length + TEMPLATE_BUILDER_START_ROW - 1)} 行`;
  }
}

function persistTemplateBuilderDraft() {
  if (!state.templateBuilder.ready) return;
  try {
    localStorage.setItem(TEMPLATE_BUILDER_STORAGE_KEY, JSON.stringify({
      projectName: state.templateBuilder.projectName,
      rows: state.templateBuilder.rows,
      savedAt: Date.now(),
    }));
    setTemplateBuilderStatus('已自动保存', 'success');
  } catch (error) {
    console.warn('template builder draft save failed', error);
    setTemplateBuilderStatus('草稿保存失败', 'error');
  }
}

function scheduleTemplateBuilderSave() {
  clearTimeout(state.templateBuilder.saveTimer);
  setTemplateBuilderStatus('正在保存…');
  state.templateBuilder.saveTimer = setTimeout(persistTemplateBuilderDraft, 350);
}

async function loadBaseTemplateBuilderRows() {
  const workbook = await XlsxPopulate.fromDataAsync(await loadBuiltinTemplateBuffer());
  const sheet = workbook.sheet(PREVIEW_SHEET_NAME);
  if (!sheet) throw new Error(`标准模板缺少工作表：${PREVIEW_SHEET_NAME}`);
  const rows = [];
  for (let row = TEMPLATE_BUILDER_START_ROW; row <= TEMPLATE_BUILDER_END_ROW; row += 1) {
    const values = [];
    for (let col = 1; col <= TEMPLATE_BUILDER_COLUMN_COUNT; col += 1) {
      const cell = sheet.cell(row, col);
      let value = '';
      try {
        const formula = cell.formula();
        value = formula ? `=${String(formula).replace(/^=/, '')}` : cell.value();
      } catch {
        value = cell.value();
      }
      values.push(value === null || value === undefined ? '' : String(value));
    }
    rows.push(values);
  }
  const cover = workbook.sheet('0-封面');
  let projectName = '';
  if (cover) {
    // 旧模板封面是「项目：DoraG」（B7），生成器模板封面是「项目名称 | 项目名」。
    const coverRange = cover.usedRange();
    const maxCoverRow = coverRange ? Math.min(coverRange.endCell().rowNumber(), 40) : 20;
    for (let row = 1; row <= maxCoverRow; row += 1) {
      const label = String(cover.cell(row, 1).value() || '').trim().replace(/[：:]\s*$/, '');
      if (label === '项目名称' || label === '项目') {
        projectName = String(cover.cell(row, 2).value() || '').trim();
        break;
      }
    }
    if (!projectName) projectName = String(cover.cell('B7').value() || '').trim();
  }
  return { projectName, rows };
}

async function initTemplateBuilder(forceReset = false) {
  if (!els.templateBuilderBody) return;
  setTemplateBuilderStatus('正在加载基础模板');
  try {
    let draft = null;
    if (!forceReset) {
      try { draft = JSON.parse(localStorage.getItem(TEMPLATE_BUILDER_STORAGE_KEY) || 'null'); } catch { draft = null; }
    }
    if (draft && Array.isArray(draft.rows) && draft.rows.length) {
      state.templateBuilder.projectName = String(draft.projectName || '');
      state.templateBuilder.rows = normalizeTemplateBuilderRows(draft.rows);
    } else {
      const base = await loadBaseTemplateBuilderRows();
      state.templateBuilder.projectName = base.projectName;
      state.templateBuilder.rows = normalizeTemplateBuilderRows(base.rows);
    }
    state.templateBuilder.ready = true;
    renderTemplateBuilder();
    persistTemplateBuilderDraft();
  } catch (error) {
    console.error(error);
    state.templateBuilder.ready = false;
    els.templateBuilderBody.innerHTML = `<tr><td class="template-builder-loading">${escapeHtml(error.message || '编辑器加载失败，请刷新后重试。')}</td></tr>`;
    setTemplateBuilderStatus('加载失败', 'error');
  }
}

function addTemplateBuilderRow() {
  if (!state.templateBuilder.ready) return;
  if (state.templateBuilder.rows.length >= TEMPLATE_BUILDER_MAX_ROWS) {
    alert(`最多支持 ${TEMPLATE_BUILDER_MAX_ROWS} 行。`);
    return;
  }
  state.templateBuilder.rows.push(Array(TEMPLATE_BUILDER_COLUMN_COUNT).fill(''));
  renderTemplateBuilder();
  scheduleTemplateBuilderSave();
  const wrap = document.getElementById('templateBuilderTableWrap');
  if (wrap) requestAnimationFrame(() => { wrap.scrollTop = wrap.scrollHeight; });
}

function deleteTemplateBuilderRow(rowIndex) {
  if (!state.templateBuilder.ready || rowIndex <= 0 || rowIndex >= state.templateBuilder.rows.length) return;
  state.templateBuilder.rows.splice(rowIndex, 1);
  renderTemplateBuilder();
  scheduleTemplateBuilderSave();
}

async function resetTemplateBuilder() {
  if (!confirm('确定恢复标准模板吗？当前在线编辑内容将被覆盖。')) return;
  localStorage.removeItem(TEMPLATE_BUILDER_STORAGE_KEY);
  state.templateBuilder.ready = false;
  els.templateBuilderBody.innerHTML = '<tr><td class="template-builder-loading">正在恢复标准模板…</td></tr>';
  await initTemplateBuilder(true);
}

function safeTemplateFileName(projectName) {
  const safe = String(projectName || '未命名项目').trim().replace(/[\\/:*?"<>|]+/g, '_').replace(/\s+/g, '_');
  return `${safe || '未命名项目'}_数据拆解模板.xlsx`;
}

async function exportTemplateBuilderWorkbook() {
  if (!state.templateBuilder.ready) {
    alert('模板编辑器尚未加载完成，请稍后再试。');
    return;
  }
  const projectName = String(state.templateBuilder.projectName || '').trim();
  if (!projectName) {
    alert('请先填写项目名称。');
    if (els.templateBuilderProjectName) els.templateBuilderProjectName.focus();
    return;
  }
  const original = els.templateBuilderExport.innerHTML;
  els.templateBuilderExport.disabled = true;
  els.templateBuilderExport.innerHTML = '<span class="material-symbols-outlined text-sm animate-spin">progress_activity</span> 正在生成';
  setTemplateBuilderStatus('正在生成文件…');
  try {
    const workbook = await XlsxPopulate.fromDataAsync(await loadBuiltinTemplateBuffer());
    const sheet = workbook.sheet(PREVIEW_SHEET_NAME);
    if (!sheet) throw new Error(`标准模板缺少工作表：${PREVIEW_SHEET_NAME}`);
    const cover = workbook.sheet('0-封面');
    if (cover) cover.cell('B7').value(projectName);

    const clearEndRow = Math.max(TEMPLATE_BUILDER_END_ROW, state.templateBuilder.rows.length + TEMPLATE_BUILDER_START_ROW - 1);
    for (let row = TEMPLATE_BUILDER_START_ROW; row <= clearEndRow; row += 1) {
      for (let col = 1; col <= TEMPLATE_BUILDER_COLUMN_COUNT; col += 1) sheet.cell(row, col).value(null);
    }
    state.templateBuilder.rows.forEach((values, rowIndex) => {
      values.forEach((value, colIndex) => {
        const cell = sheet.cell(rowIndex + TEMPLATE_BUILDER_START_ROW, colIndex + 1);
        if (typeof value === 'string' && value.startsWith('=')) {
          cell.formula(value.slice(1));
        } else if (typeof value === 'string' && value.trim() !== '' && /^-?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(value.trim())) {
          cell.value(Number(value));
        } else {
          cell.value(value);
        }
      });
    });
    forceFullCalcOnLoad(workbook);
    const blob = await workbook.outputAsync();
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement('a');
    anchor.href = url;
    anchor.download = safeTemplateFileName(projectName);
    document.body.appendChild(anchor);
    anchor.click();
    anchor.remove();
    URL.revokeObjectURL(url);
    persistTemplateBuilderDraft();
    setTemplateBuilderStatus('导出完成', 'success');
  } catch (error) {
    console.error(error);
    setTemplateBuilderStatus('生成失败', 'error');
    alert(`模板生成失败：${error.message || '未知错误'}`);
  } finally {
    els.templateBuilderExport.disabled = false;
    els.templateBuilderExport.innerHTML = original;
  }
}

// ---------- Independent data export workflow ----------
function setDataExportStatus(element, text, stateName = '') {
  if (!element) return;
  element.textContent = text;
  element.classList.toggle('is-complete', stateName === 'complete');
  element.classList.toggle('is-skipped', stateName === 'skipped');
}

function getDataExportTemplate() {
  return state.templateItems.find((item) => item.id === state.dataExport.templateId) || null;
}

function refreshDataExportTemplateSelect(items = state.templateItems) {
  if (!els.dataExportTemplateSelect) return;
  const options = ['<option value="">-- 请选择一个项目模板 --</option>'];
  items.forEach((item) => {
    const selected = item.id === state.dataExport.templateId ? ' selected' : '';
    options.push(`<option value="${escapeHtml(item.id)}"${selected}>${escapeHtml(item.name)}</option>`);
  });
  els.dataExportTemplateSelect.innerHTML = options.join('');
  if (state.dataExport.templateId && !items.some((item) => item.id === state.dataExport.templateId)) {
    state.dataExport.templateId = '';
  }
  els.dataExportTemplateSelect.value = state.dataExport.templateId;
  if (els.dataExportTemplateHint) {
    els.dataExportTemplateHint.textContent = items.length
      ? '模板已就绪。选择后可继续导入 CSV 或 Excel 文件。'
      : '暂无可用模板，请先到「项目模板管理」新增模板。';
  }
  renderDataExportWorkflow();
}

function renderDataExportWorkflow() {
  if (!els.dataExportFileList) return;
  const template = getDataExportTemplate();
  const files = state.dataExport.files;
  const previewed = files.filter((item) => item.processedRows && item.processedRows.length);

  setDataExportStatus(els.dataExportTemplateStatus, template ? '已选择' : '待选择', template ? 'complete' : '');
  setDataExportStatus(els.dataExportImportStatus, files.length ? `已导入 ${files.length} 个` : (template ? '待导入' : '等待模板'), files.length ? 'complete' : '');
  if (!files.length) setDataExportStatus(els.dataExportPreviewStatus, '等待文件');
  else if (previewed.length === files.length) setDataExportStatus(els.dataExportPreviewStatus, '已生成', 'complete');
  else setDataExportStatus(els.dataExportPreviewStatus, '待预览');
  if (!files.length || !previewed.length) setDataExportStatus(els.dataExportRunStatus, '等待预览');
  else if (previewed.length === files.length) setDataExportStatus(els.dataExportRunStatus, '可导出', 'complete');
  else setDataExportStatus(els.dataExportRunStatus, '部分可导出');

  els.dataExportPreviewBtn.disabled = !template || !files.length;
  els.dataExportResultActions.classList.toggle('hidden', !previewed.length);
  els.dataExportReimportBtn.classList.toggle('hidden', !files.length);
  els.dataExportDropzone.classList.toggle('hidden', files.length > 0);
  els.dataExportFileList.classList.toggle('hidden', !files.length);

  if (!template) els.dataExportPreviewTip.textContent = '请先从模板库选择一个项目模板。';
  else if (!files.length) els.dataExportPreviewTip.textContent = `已选择模板：${template.name}。请继续导入 CSV 或 Excel。`;
  else if (previewed.length === files.length) els.dataExportPreviewTip.textContent = `已生成 ${previewed.length} 个文件的在线预览，可通过上方标签切换查看。`;
  else els.dataExportPreviewTip.textContent = `共 ${files.length} 个文件待生成在线预览。CSV 将先在浏览器中适配模板，Excel 将直接读取功耗采集数据表。`;

  if (!previewed.length) els.dataExportTip.textContent = '请先在第三步生成在线预览。';
  else if (previewed.length === files.length) els.dataExportTip.textContent = `已准备 ${previewed.length} 个文件，可保存到本地或选择一个文件导出到飞书云文档。`;
  else els.dataExportTip.textContent = `已有 ${previewed.length} 个文件可导出，另有 ${files.length - previewed.length} 个文件尚未生成预览。`;

  els.dataExportFileList.innerHTML = files.map((item) => {
    const isExcel = item.inputType === 'excel';
    const ready = item.processedRows && item.processedRows.length;
    const meta = isExcel ? (ready ? 'Excel · 已读取预览' : 'Excel · 待预览') : (ready ? 'CSV · 已生成预览' : `${getRowCount(item.csvRows)} 行 · 待适配`);
    return `<div class="analysis-file-item">
      <span class="analysis-file-item-icon"><span class="material-symbols-outlined">${isExcel ? 'table_view' : 'description'}</span></span>
      <span class="analysis-file-item-main"><span class="analysis-file-item-name" title="${escapeHtml(item.fileName)}">${escapeHtml(item.fileName)}</span><span class="analysis-file-item-meta">${meta}</span></span>
      <span class="analysis-file-type ${isExcel ? 'is-excel' : ''}">${isExcel ? 'Excel' : 'CSV'}</span>
    </div>`;
  }).join('');
  refreshDataExportDestinationControls(previewed);
  renderDataExportPreview();
}

async function handleDataExportFiles(fileList) {
  const template = getDataExportTemplate();
  if (!template) { alert('请先在第一步选择项目模板，再导入文件。'); return; }
  const files = Array.from(fileList || []).filter((file) => file && /\.(csv|xlsx)$/i.test(file.name));
  if (!files.length) { alert('请选择 .csv 或 .xlsx 格式文件。'); return; }
  if (files.length > DATA_EXPORT_MAX_FILES) { alert(`一次最多导入 ${DATA_EXPORT_MAX_FILES} 个文件。`); return; }

  const results = await Promise.all(files.map(async (file) => {
    try {
      if (/\.xlsx$/i.test(file.name)) {
        const buffer = await file.arrayBuffer();
        await XlsxPopulate.fromDataAsync(buffer.slice(0));
        return { id: genDatasetId(), inputType: 'excel', fileName: file.name, originalBlob: file, workbookBlob: file, processedRows: [], processedMerges: [], projectId: template.id, projectName: template.name };
      }
      const rows = parseCsvText(await file.text());
      const detected = detectHeaderRow(rows);
      return { id: genDatasetId(), inputType: 'csv', fileName: file.name, csvRows: rows, csvHeaderRowIndex: detected.headerRowIndex, csvDataStartRow: detected.dataStartRow, processedRows: [], processedMerges: [], workbookBlob: null, projectId: template.id, projectName: template.name };
    } catch (error) {
      console.error(error);
      alert(`文件「${file.name}」读取失败，已跳过。`);
      return null;
    }
  }));
  state.dataExport.files = results.filter(Boolean);
  state.dataExport.activePreviewId = null;
  els.dataExportPreviewBtn.innerHTML = '<span class="material-symbols-outlined">preview</span> 生成在线预览';
  renderDataExportWorkflow();
}

function renderDataExportPreview() {
  if (!els.dataExportPreviewPanel) return;
  const previewed = state.dataExport.files.filter((item) => item.processedRows && item.processedRows.length);
  if (!previewed.length) {
    els.dataExportPreviewTabs.classList.add('hidden');
    els.dataExportPreviewPanel.classList.add('hidden');
    els.dataExportPreviewHead.innerHTML = '';
    els.dataExportPreviewBody.innerHTML = '';
    return;
  }
  let active = previewed.find((item) => item.id === state.dataExport.activePreviewId);
  if (!active) {
    active = previewed[0];
    state.dataExport.activePreviewId = active.id;
  }
  els.dataExportPreviewTabs.classList.toggle('hidden', previewed.length <= 1);
  els.dataExportPreviewTabs.innerHTML = previewed.map((item, index) => `<button type="button" class="ds-tab ${item.id === active.id ? 'ds-tab-active' : ''}" data-data-export-preview="${escapeHtml(item.id)}"><span class="ds-dot" style="background:${DS_COLORS[index % DS_COLORS.length]}"></span><span class="ds-name">${escapeHtml(item.fileName)}</span></button>`).join('');
  els.dataExportPreviewPanel.classList.remove('hidden');
  const originalIndices = state.processedColIndices;
  try {
    state.processedColIndices = null;
    renderProcessedIntoTable(active, els.dataExportPreviewHead, els.dataExportPreviewBody);
  } finally {
    state.processedColIndices = originalIndices;
  }
  els.dataExportPreviewMeta.textContent = `${getRowCount(active.processedRows)} 行 × ${getColCount(active.processedRows)} 列`;
  initResizableTables(els.dataExportPreviewPanel);
  applyStickyColumns(els.dataExportPreviewPanel);
}

async function generateDataExportPreview() {
  const files = state.dataExport.files;
  if (!getDataExportTemplate() || !files.length) return;
  els.dataExportPreviewBtn.disabled = true;
  const failures = [];
  try {
    for (let index = 0; index < files.length; index += 1) {
      const item = files[index];
      els.dataExportPreviewBtn.innerHTML = `<span class="material-symbols-outlined animate-spin">progress_activity</span> 正在生成预览 ${index + 1}/${files.length}`;
      try {
        if (item.inputType === 'excel') {
          const buffer = await item.originalBlob.arrayBuffer();
          const workbook = await XlsxPopulate.fromDataAsync(buffer.slice(0));
          const sheet = workbook.sheet(PREVIEW_SHEET_NAME) || workbook.sheet(0);
          if (!sheet) throw new Error(`未找到“${PREVIEW_SHEET_NAME}”工作表`);
          const preview = readSheetRows(sheet, 200, 60);
          item.processedRows = preview.rows;
          item.processedMerges = preview.merges;
        } else {
          await buildDatasetResult(item);
        }
      } catch (error) {
        console.error(error);
        item.processedRows = [];
        item.processedMerges = [];
        failures.push(item.fileName);
      }
    }
    const firstReady = files.find((item) => item.processedRows && item.processedRows.length);
    state.dataExport.activePreviewId = firstReady ? firstReady.id : null;
    els.dataExportPreviewBtn.innerHTML = '<span class="material-symbols-outlined">refresh</span> 重新生成在线预览';
    if (failures.length) alert(`${failures.length} 个文件未能生成预览：${failures.join('、')}`);
  } finally {
    els.dataExportPreviewBtn.disabled = false;
    renderDataExportWorkflow();
  }
}

function getReadyDataExportFiles() {
  return state.dataExport.files.filter((item) => item.processedRows && item.processedRows.length);
}

function safeExportBaseName(name, fallback = '功耗拆解结果') {
  const safe = String(name || '').trim().replace(/[\\/:*?"<>|]+/g, '_').replace(/[. ]+$/g, '');
  return safe || fallback;
}

function getDataExportBlob(item) {
  return item.inputType === 'csv' ? item.workbookBlob : item.originalBlob;
}

function getDataExportExtension(item) {
  return item.inputType === 'csv' ? '.xlsx' : (item.fileName.match(/\.[^.]+$/)?.[0] || '.xlsx');
}

function refreshDataExportDestinationControls(readyFiles = getReadyDataExportFiles()) {
  const options = readyFiles.map((item) => `<option value="${escapeHtml(item.id)}">${escapeHtml(item.fileName)}</option>`).join('');
  [els.dataExportCloudNewSource, els.dataExportCloudExistingSource].forEach((select) => {
    if (!select) return;
    const previous = select.value;
    select.innerHTML = options || '<option value="">暂无可导出数据</option>';
    if (readyFiles.some((item) => item.id === previous)) select.value = previous;
  });
  const active = readyFiles.find((item) => item.id === state.dataExport.activePreviewId) || readyFiles[0];
  if (active) {
    if (els.dataExportCloudNewSource && !els.dataExportCloudNewSource.value) els.dataExportCloudNewSource.value = active.id;
    if (els.dataExportCloudExistingSource && !els.dataExportCloudExistingSource.value) els.dataExportCloudExistingSource.value = active.id;
  }
  if (els.dataExportLocalName && !els.dataExportLocalName.value && readyFiles.length) {
    const template = getDataExportTemplate();
    els.dataExportLocalName.value = safeExportBaseName(template ? `${template.name}_功耗拆解结果` : '功耗拆解结果');
  }
  if (els.dataExportCloudName && !els.dataExportCloudName.value && readyFiles.length) {
    const template = getDataExportTemplate();
    els.dataExportCloudName.value = safeExportBaseName(template ? `${template.name}_功耗拆解结果` : '功耗拆解结果');
  }
}

function renderDataExportDestination() {
  const destination = state.dataExport.destination;
  els.dataExportLocalPanel.classList.toggle('hidden', destination !== 'local');
  els.dataExportCloudNewPanel.classList.toggle('hidden', destination !== 'cloud-new');
  els.dataExportCloudExistingPanel.classList.toggle('hidden', destination !== 'cloud-existing');
  els.dataExportDestinationRadios.forEach((radio) => {
    radio.checked = radio.value === destination;
    radio.closest('.export-destination-option').classList.toggle('is-active', radio.checked);
  });
}

function setDataExportDestinationStatus(message = '', tone = '') {
  if (!els.dataExportDestinationStatus) return;
  els.dataExportDestinationStatus.textContent = message;
  els.dataExportDestinationStatus.dataset.tone = tone;
  els.dataExportDestinationStatus.classList.toggle('hidden', !message);
}

async function chooseDataExportDirectory() {
  if (!window.showDirectoryPicker) {
    setDataExportDestinationStatus('当前浏览器不支持直接选择目录，保存时将使用浏览器默认下载目录。', 'warning');
    return;
  }
  try {
    const handle = await window.showDirectoryPicker({ mode: 'readwrite' });
    state.dataExport.directoryHandle = handle;
    els.dataExportFolderName.textContent = `已选择：${handle.name}`;
    setDataExportDestinationStatus('保存目录已选择。', 'success');
  } catch (error) {
    if (error && error.name !== 'AbortError') setDataExportDestinationStatus(`目录选择失败：${error.message}`, 'error');
  }
}

async function saveBlobToDirectory(directoryHandle, fileName, blob) {
  const fileHandle = await directoryHandle.getFileHandle(fileName, { create: true });
  const writable = await fileHandle.createWritable();
  await writable.write(blob);
  await writable.close();
}

function downloadNamedBlob(blob, fileName) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = fileName;
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

async function saveDataExportLocally() {
  const readyFiles = getReadyDataExportFiles();
  if (!readyFiles.length) return;
  const baseName = safeExportBaseName(els.dataExportLocalName.value);
  const button = els.dataExportLocalSaveBtn;
  const original = button.innerHTML;
  button.disabled = true;
  button.innerHTML = '<span class="material-symbols-outlined text-sm animate-spin">progress_activity</span>正在保存';
  setDataExportDestinationStatus('正在保存文件…');
  try {
    for (let index = 0; index < readyFiles.length; index += 1) {
      const item = readyFiles[index];
      const blob = getDataExportBlob(item);
      if (!blob) continue;
      const suffix = readyFiles.length > 1 ? `_${safeExportBaseName(item.fileName.replace(/\.[^.]+$/, ''), `文件${index + 1}`)}` : '';
      const fileName = `${baseName}${suffix}${getDataExportExtension(item)}`;
      if (state.dataExport.directoryHandle) await saveBlobToDirectory(state.dataExport.directoryHandle, fileName, blob);
      else downloadNamedBlob(blob, fileName);
      if (!state.dataExport.directoryHandle) await new Promise((resolve) => setTimeout(resolve, 250));
    }
    setDataExportDestinationStatus(`已保存 ${readyFiles.length} 个文件${state.dataExport.directoryHandle ? `到「${state.dataExport.directoryHandle.name}」` : '到浏览器下载目录'}。`, 'success');
  } catch (error) {
    console.error(error);
    setDataExportDestinationStatus(`本地保存失败：${error.message || '未知错误'}`, 'error');
  } finally {
    button.disabled = false;
    button.innerHTML = original;
  }
}

function normalizeCloudCellValue(value) {
  if (value === null || value === undefined) return '';
  if (typeof value === 'number' || typeof value === 'boolean' || typeof value === 'string') return value;
  if (value instanceof Date) return value.toISOString();
  return String(value);
}

function getCloudExportItem(select) {
  const item = state.dataExport.files.find((file) => file.id === select.value);
  if (!item || !item.processedRows || !item.processedRows.length) throw new Error('请选择已生成预览的导出内容');
  return item;
}

async function getCloudExportHeaders() {
  const config = window.POWER_ANALYSIS_CONFIG || {};
  const headers = { 'Content-Type': 'application/json' };
  if (config.supabasePublishableKey) headers.apikey = config.supabasePublishableKey;
  let accessToken = '';
  try {
    const client = window.powerAuth && window.powerAuth.client;
    if (client) {
      const { data } = await client.auth.getSession();
      accessToken = data && data.session ? data.session.access_token : '';
    }
  } catch (error) {
    console.warn('读取登录会话失败。', error);
  }
  if (!accessToken) throw new Error('导出到云文档需要先使用账号登录');
  headers.Authorization = `Bearer ${accessToken}`;
  return headers;
}

async function callCloudExport(payload) {
  const config = window.POWER_ANALYSIS_CONFIG || {};
  const endpoint = config.cloudExportEndpoint || (config.supabaseUrl ? `${config.supabaseUrl}/functions/v1/lark-sheet-export` : '');
  if (!endpoint) throw new Error('尚未配置云文档导出服务地址');
  const response = await fetch(endpoint, {
    method: 'POST',
    headers: await getCloudExportHeaders(),
    body: JSON.stringify(payload),
  });
  const result = await response.json().catch(() => ({}));
  if (!response.ok || !result.ok) throw new Error(result.error || `云文档服务请求失败（${response.status}）`);
  return result;
}

function buildCloudExportData(item) {
  const width = getColCount(item.processedRows);
  return item.processedRows.map((row) => Array.from({ length: width }, (_, index) => normalizeCloudCellValue(row[index])));
}

async function runCloudExport(mode) {
  const isNew = mode === 'new';
  const select = isNew ? els.dataExportCloudNewSource : els.dataExportCloudExistingSource;
  const button = isNew ? els.dataExportCloudCreateBtn : els.dataExportCloudWriteBtn;
  const original = button.innerHTML;
  button.disabled = true;
  button.innerHTML = '<span class="material-symbols-outlined text-sm animate-spin">progress_activity</span>正在导出';
  setDataExportDestinationStatus('正在连接飞书云文档服务…');
  try {
    const item = getCloudExportItem(select);
    const payload = {
      action: isNew ? 'create' : 'write',
      title: isNew ? safeExportBaseName(els.dataExportCloudName.value) : undefined,
      folder: isNew ? els.dataExportCloudFolder.value.trim() : undefined,
      documentUrl: isNew ? undefined : els.dataExportCloudUrl.value.trim(),
      sheetMode: isNew ? 'new' : els.dataExportCloudSheetMode.value,
      sheetName: isNew ? safeExportBaseName(item.fileName.replace(/\.[^.]+$/, ''), '拆解结果') : els.dataExportCloudSheetName.value.trim(),
      startCell: isNew ? 'A1' : els.dataExportCloudStartCell.value.trim().toUpperCase(),
      values: buildCloudExportData(item),
    };
    if (!isNew && !payload.documentUrl) throw new Error('请粘贴已有云文档链接');
    if (!payload.sheetName) throw new Error(payload.sheetMode === 'new' ? '请输入新 Sheet 名称' : '请输入已有 Sheet 名称');
    if (!/^([A-Z]+)([1-9]\d*)$/.test(payload.startCell)) throw new Error('写入起点格式不正确，请使用 A1、B2 等格式');
    const result = await callCloudExport(payload);
    setDataExportDestinationStatus(isNew ? '云文档已创建并写入完成。' : '数据已写入云文档。', 'success');
    if (result.url) window.open(result.url, '_blank', 'noopener,noreferrer');
  } catch (error) {
    console.error(error);
    setDataExportDestinationStatus(`云文档导出失败：${error.message || '未知错误'}`, 'error');
  } finally {
    button.disabled = false;
    button.innerHTML = original;
  }
}

function updateCloudSheetMode() {
  const existing = els.dataExportCloudSheetMode.value === 'existing';
  els.dataExportCloudSheetNameLabel.textContent = existing ? '已有 Sheet 名称' : '新 Sheet 名称';
  els.dataExportCloudSheetName.placeholder = existing ? '请输入目标 Sheet 名称' : '例如：本次拆解结果';
  els.dataExportCloudStartCellField.classList.toggle('hidden', !existing);
}

// ---------- Template list: pagination + views ----------
function switchTemplateView(view) {
  state.templateView = view;
  const isList = view === 'list';
  const isDetail = view === 'detail';
  const isUpload = view === 'upload';
  els.templateListView.classList.toggle('hidden', !isList);
  els.templateDetailView.classList.toggle('hidden', !isDetail);
  els.templateUploadView.classList.toggle('hidden', !isUpload);
  if (isDetail) renderTemplateDetail();
}

async function refreshTemplateList() {
  let serverItems = [];
  let serverErr = null;
  try {
    serverItems = await templateApi.list();
    if (!Array.isArray(serverItems)) serverItems = [];
    state.templatesLoadError = null;
  } catch (error) {
    serverErr = error;
    state.templatesLoadError = error && error.message ? error.message : String(error);
    console.warn('failed to load templates from backend', error);
  }

  // Normalize the backend records into the shape the rest of the UI expects.
  const items = serverItems.map((rec) => ({
    id: rec.id,
    name: rec.name || rec.id,
    fileName: rec.fileName || `${rec.name || rec.id}.xlsx`,
    size: Number(rec.sizeBytes || 0),
    sizeBytes: Number(rec.sizeBytes || 0),
    version: Number(rec.version || 1),
    createdAt: rec.createdAt ? Date.parse(rec.createdAt) : Date.now(),
    updatedAt: rec.updatedAt ? Date.parse(rec.updatedAt) : Date.now(),
    createdBy: rec.createdBy || '',
    updatedBy: rec.updatedBy || '',
    // v74：保留模板类型，列表/详情据此区分拆解模板与分析模板
    kind: rec.kind || (rec.data && rec.data.kind) || '',
    // v76：同一个项目保存的多个产物按 projectId 归到同一文件夹
    projectId: rec.projectId || (rec.data && rec.data.project_id) || '',
    source: 'server',
  }));

  items.sort((a, b) => (b.updatedAt || 0) - (a.updatedAt || 0));
  state.templateItems = items;

  // If the server-side list changed the active project's version, drop the
  // cached buffer so the next use will re-download the latest bytes.
  if (state.activeProject) {
    const match = items.find((it) => it.id === state.activeProject.id);
    if (!match) {
      state.activeProject = null;
    } else if (state.activeProject.version !== match.version) {
      state.activeProject = Object.assign({}, match);
    } else {
      state.activeProject = Object.assign({}, match, {
        buffer: state.activeProject.buffer,
      });
    }
  }

  refreshProjectSelect(items);
  refreshDataExportTemplateSelect(items);

  const totalPages = Math.max(1, Math.ceil(items.length / TEMPLATE_PAGE_SIZE));
  if (state.templatePage > totalPages) state.templatePage = totalPages;
  if (state.templatePage < 1) state.templatePage = 1;

  renderTemplateListPage();
  if (state.templateView === 'detail') renderTemplateDetail();

  if (serverErr && els.mainStatus) {
    // Non-fatal notification. Other CSV/preview flows keep working.
    console.warn('[templates] backend unreachable — see /api/templates for details');
  }
}

function renderTemplateRowHtml(item, options) {
  const opts = options || {};
  const isActive = state.activeProject && state.activeProject.id === item.id;
  const by = item.updatedBy ? ` · 由 ${escapeHtml(item.updatedBy)}` : '';
  // v74：拆解模板 / 配置文件与分析模板在列表里区分开，避免把生成物当分析模板「使用」
  const isDisassembly = isDisassemblyTemplate(item);
  const isConfig = isConfigTemplate(item);
  const isBuilder = isDisassembly || isConfig;
  const source = getBuilderSource(item.id);
  const version = Number(item.version) || 1;
  const builderSources = opts.sources || readBuilderSources();
  const canResume = Boolean(source) && (!source.rootId
    || latestBuilderVersionOfRoot(source.rootId, builderSources) === (Number(source.version) || version));
  const kindBadge = isBuilder && !opts.insideGroup
    ? `<span class="template-kind-badge${isConfig ? ' is-config' : ''}">${templateKindLabel(item)} · v${version}</span>`
    : '';
  const title = opts.insideGroup
    ? `<span class="template-kind-badge${isConfig ? ' is-config' : ''}">${templateKindLabel(item)} · v${version}</span>`
    : escapeHtml(item.name) + kindBadge;
  const actions = isBuilder
    ? (canResume
      ? `<button class="template-btn template-btn-primary template-btn-sm" data-action="resume" data-id="${item.id}">继续编辑</button>`
      : '<span class="template-kind-archived">历史版本</span>')
      + `<button class="template-btn template-btn-secondary template-btn-sm" data-action="detail" data-id="${item.id}" title="进入详情（下载 / 删除）">
          <span class="material-symbols-outlined text-sm">chevron_right</span>
        </button>`
    : `<button class="template-btn template-btn-primary template-btn-sm" data-action="use" data-id="${item.id}">使用</button>
        <button class="template-btn template-btn-secondary template-btn-sm" data-action="detail" data-id="${item.id}" title="进入详情（下载 / 上传 / 删除）">
          <span class="material-symbols-outlined text-sm">chevron_right</span>
        </button>`;
  return `
    <div class="template-item ${isActive ? 'template-item-active' : ''}" data-id="${item.id}" data-role="row">
      <div class="ti-main">
        <span class="material-symbols-outlined ${isConfig ? 'text-sky-600' : (isDisassembly ? 'text-indigo-600' : 'text-emerald-600')}" style="font-size:18px">${isConfig ? 'folder_zip' : (isDisassembly ? 'table_view' : 'description')}</span>
        <div class="min-w-0 flex-1">
          <div class="ti-name">
            ${title}
            ${isActive ? '<span class="active-badge">当前使用</span>' : ''}
          </div>
          <div class="ti-meta">${escapeHtml(item.fileName)} · ${formatSize(item.size)} · ${formatTime(item.updatedAt)}${by}</div>
        </div>
      </div>
      <div class="ti-actions">
        ${actions}
      </div>
    </div>`;
}

// v76：同一个项目保存的拆解模板 / 配置文件归到一个文件夹
function renderTemplateListPage() {
  const items = state.templateItems;
  if (!items.length) {
    const errMsg = state.templatesLoadError
      ? `<div class="text-red-500 mt-1">加载失败：${escapeHtml(state.templatesLoadError)}</div>`
      : '';
    els.templateList.innerHTML = `
      <div class="empty-state rounded-xl p-3 text-slate-500 bg-white border border-dashed border-slate-200 text-center text-xs">
        暂无保存的项目模板${errMsg}
      </div>`;
    els.templatePaginationBar.classList.add('hidden');
    return;
  }

  // 拆解模板 / 配置文件按项目（projectId，缺失时退化为项目名）聚合，其它模板保持平铺
  const builderSources = readBuilderSources();
  const projectsStore = readBuilderProjectsStore();
  const groups = new Map();
  const entries = [];
  items.forEach((item) => {
    if (!isBuilderTemplate(item)) {
      entries.push({ type: 'item', item: item });
      return;
    }
    const key = builderTemplateGroupKey(item);
    if (!groups.has(key)) {
      // v79：项目改名后，模板库文件夹标题跟着本地的项目名走（记录本身不改名）
      const localProject = item.projectId ? projectsStore.items[item.projectId] : null;
      const groupName = (localProject && localProject.name) || item.name || '未命名项目';
      const group = { key: key, name: groupName, items: [], projectId: item.projectId || '' };
      groups.set(key, group);
      entries.push({ type: 'group', key: key });
    }
    groups.get(key).items.push(item);
  });

  const totalPages = Math.max(1, Math.ceil(entries.length / TEMPLATE_PAGE_SIZE));
  const page = Math.min(state.templatePage, totalPages);
  // 分组后「页码」按文件夹 / 平铺入口算，和文件条数不同，夹紧结果要写回 state，
  // 否则翻页按钮会拿着越界的旧页码原地打转
  state.templatePage = page;
  const start = (page - 1) * TEMPLATE_PAGE_SIZE;
  const pageEntries = entries.slice(start, start + TEMPLATE_PAGE_SIZE);

  state.templateGroupCollapsed = state.templateGroupCollapsed || {};
  els.templateList.innerHTML = pageEntries.map((entry) => {
    if (entry.type === 'item') return renderTemplateRowHtml(entry.item, { sources: builderSources });
    const group = groups.get(entry.key);
    const collapsed = Boolean(state.templateGroupCollapsed[entry.key]);
    const count = group.items.length;
    const summary = group.items
      .map((it) => templateKindLabel(it) + ' v' + (Number(it.version) || 1))
      .join(' · ');
    const latest = group.items.reduce((max, it) => Math.max(max, Number(it.updatedAt) || 0), 0);
    return `
      <div class="template-project-group" data-group-key="${escapeHtml(group.key)}">
        <button type="button" class="template-project-group-head${collapsed ? ' is-collapsed' : ''}"
          data-action="toggle-group" data-group-key="${escapeHtml(group.key)}" aria-expanded="${collapsed ? 'false' : 'true'}">
          <span class="material-symbols-outlined tpg-icon">${collapsed ? 'folder' : 'folder_open'}</span>
          <span class="tpg-name">${escapeHtml(group.name)}</span>
          <span class="tpg-count">${count} 个文件</span>
          <span class="tpg-summary">${escapeHtml(summary)}</span>
          <span class="tpg-time">${formatTime(latest)}</span>
          <span class="material-symbols-outlined tpg-chevron">${collapsed ? 'chevron_right' : 'expand_more'}</span>
        </button>
        <div class="template-project-group-body${collapsed ? ' hidden' : ''}">
          ${group.items.map((item) => renderTemplateRowHtml(item, { insideGroup: true, sources: builderSources })).join('')}
        </div>
      </div>`;
  }).join('');

  els.templatePaginationBar.classList.toggle('hidden', totalPages <= 1);
  els.templatePageInfo.textContent = `共 ${items.length} 项 · 第 ${page} / ${totalPages} 页`;
  els.templatePrevBtn.disabled = page <= 1;
  els.templatePrevBtn.classList.toggle('opacity-40', page <= 1);
  els.templateNextBtn.disabled = page >= totalPages;
  els.templateNextBtn.classList.toggle('opacity-40', page >= totalPages);
}

function renderTemplateDetail() {
  const id = state.templateDetailId;
  const item = state.templateItems.find((x) => x.id === id);
  if (!item) {
    els.templateDetailBody.innerHTML = `<div class="empty-state rounded-xl p-3 text-slate-500 bg-white border border-dashed border-slate-200 text-center text-xs">未找到模板，可能已被删除。</div>`;
    return;
  }
  const isActive = state.activeProject && state.activeProject.id === item.id;
  const isDisassembly = isDisassemblyTemplate(item);
  const isConfig = isConfigTemplate(item);
  const isBuilder = isDisassembly || isConfig;
  const source = getBuilderSource(item.id);
  const canResume = Boolean(source);
  const primaryAction = isBuilder
    ? (canResume
      ? `<button class="template-btn template-btn-primary" data-action="resume" data-id="${item.id}">
          <span class="material-symbols-outlined text-sm">edit</span>
          继续编辑
        </button>`
      : '<span class="template-kind-archived">已归档：请编辑最新版本</span>')
    : `<button class="template-btn template-btn-primary" data-action="use" data-id="${item.id}">
        <span class="material-symbols-outlined text-sm">check_circle</span>
        使用此模板
      </button>`;
  const replaceAction = isBuilder
    ? ''
    : `<button class="template-btn template-btn-primary admin-only-btn" data-action="replace" data-id="${item.id}" title="上传新文件替换此模板（管理员）">
        <span class="material-symbols-outlined text-sm">upload</span>
        上传替换
      </button>`;
  els.templateDetailBody.innerHTML = `
    <div class="template-detail-card">
      <div class="flex items-start justify-between gap-2 flex-wrap">
        <div class="min-w-0">
          <div class="template-detail-title">
            ${escapeHtml(item.name)}
            ${isBuilder ? `<span class="template-kind-badge${isConfig ? ' is-config' : ''}">${templateKindLabel(item)}</span>` : ''}
            ${isActive ? '<span class="active-badge">当前使用</span>' : ''}
          </div>
          <div class="template-detail-meta">
            文件：${escapeHtml(item.fileName)}<br/>
            大小：${formatSize(item.size)} · 版本：v${item.version || 1}<br/>
            更新：${formatTime(item.updatedAt)}${item.updatedBy ? ` · 由 ${escapeHtml(item.updatedBy)}` : ''}
          </div>
          ${isDisassembly ? '<div class="template-detail-note">拆解模板由「新建项目拆解模板」生成，共 8 个 Sheet，不参与功耗分析数据解析。继续编辑后保存会生成新的版本，历史版本保留。</div>' : ''}
          ${isConfig ? '<div class="template-detail-note">配置文件由「配置文件生成」生成，是一个 zip 包：内含各 SPM 芯片的 .conf 与 config_package.json，不参与功耗分析数据解析。继续编辑会还原采样通道与生成参数，保存后生成新的版本。</div>' : ''}
        </div>
      </div>
      <div class="mt-3 flex flex-wrap gap-2">
        ${primaryAction}
        <button class="template-btn template-btn-secondary" data-action="download" data-id="${item.id}">
          <span class="material-symbols-outlined text-sm">download</span>
          下载模板
        </button>
        <button class="template-btn template-btn-secondary admin-only-btn" data-action="rename" data-id="${item.id}" title="重命名此模板（管理员）">
          <span class="material-symbols-outlined text-sm">edit</span>
          重命名
        </button>
        ${replaceAction}
        <button class="template-btn template-btn-danger admin-only-btn" data-action="delete" data-id="${item.id}">
          <span class="material-symbols-outlined text-sm">delete</span>
          删除模板
        </button>
      </div>
    </div>
  `;
}

function refreshProjectSelect(items) {
  if (!els.projectSelect) return;
  const activeId = state.activeProject ? state.activeProject.id : '';
  const opts = ['<option value="">-- 请选择一个项目 --</option>'];
  for (const it of items) {
    const sel = it.id === activeId ? ' selected' : '';
    opts.push(`<option value="${escapeHtml(it.id)}"${sel}>${escapeHtml(it.name)}</option>`);
  }
  els.projectSelect.innerHTML = opts.join('');
  if (activeId) els.projectSelect.value = activeId;
  if (!items.length) {
    els.projectSelectHint.textContent = '暂无可用项目，请在右侧"项目模板管理"新增模板。';
  } else {
    els.projectSelectHint.textContent = '选择后将自动把该项目的模板设为当前使用模板。';
  }
}

// ---------- Template blob cache (IndexedDB) ----------
// The metadata list always comes from the backend (`templateApi.list()`),
// but the xlsx binary is cached locally per (id, version). This dramatically
// speeds up "generate result" and template downloads once a template has
// been fetched once. Cache key = tpl_${id}_v${version}.

function templateCacheKey(id, version) {
  return `tpl_${id}_v${version || 1}`;
}

async function loadTemplateBufferCached(templateItem) {
  if (!templateItem || !templateItem.id) throw new Error('无效的模板记录');
  const key = templateCacheKey(templateItem.id, templateItem.version);

  // Fast path: in-memory buffer on the active project.
  if (state.activeProject && state.activeProject.id === templateItem.id
      && state.activeProject.version === templateItem.version
      && state.activeProject.buffer) {
    return state.activeProject.buffer;
  }

  // Try IndexedDB.
  try {
    const cached = await dbGet(key);
    if (cached && cached.buffer && cached.version === templateItem.version) {
      return cached.buffer;
    }
  } catch (e) { console.warn('template cache read failed', e); }

  // Fallback: download from backend.
  const dl = await templateApi.download(templateItem.id);
  const buffer = dl.buffer;

  try {
    await dbPut({
      id: key,
      templateId: templateItem.id,
      name: templateItem.name,
      fileName: templateItem.fileName,
      version: templateItem.version,
      size: buffer.byteLength,
      updatedAt: templateItem.updatedAt,
      buffer,
    });
    await pruneStaleBlobCacheForTemplate(templateItem.id, templateItem.version);
  } catch (e) { console.warn('template cache write failed', e); }

  return buffer;
}

async function pruneStaleBlobCacheForTemplate(templateId, keepVersion) {
  try {
    const all = await dbGetAll();
    for (const rec of all) {
      if (rec && rec.templateId === templateId && rec.version !== keepVersion) {
        try { await dbDelete(rec.id); } catch (e) { /* ignore */ }
      }
    }
  } catch (e) { /* ignore */ }
}

async function pruneObsoleteBlobCache() {
  // Drop any cached blobs whose template no longer exists on the server.
  try {
    const [all, serverItems] = await Promise.all([dbGetAll(), templateApi.list().catch(() => [])]);
    const validKeys = new Set();
    (serverItems || []).forEach((it) => validKeys.add(templateCacheKey(it.id, it.version)));
    for (const rec of all) {
      // Legacy records used the templateId as the key. Delete anything that
      // is neither a valid current cache entry nor an unknown legacy shape.
      if (rec && rec.id && rec.id.startsWith('tpl_') && rec.id.indexOf('_v') !== -1) {
        if (!validKeys.has(rec.id)) {
          try { await dbDelete(rec.id); } catch (e) { /* ignore */ }
        }
      }
    }
  } catch (e) { /* ignore */ }
}

// ---------- Template actions ----------
async function useTemplate(id) {
  const record = state.templateItems.find((x) => x.id === id);
  if (!record) { alert('未找到该模板，可能已被删除或与服务端不同步。'); return; }
  state.activeProject = Object.assign({}, record);
  applyDefaultProjectToDatasets(record);
  resetAllProcessed();
  updateSummary();
  renderPreview();
  refreshTemplateList();
  // Warm the local cache in the background so downstream export is snappy.
  loadTemplateBufferCached(record).catch((error) => {
    console.warn('warm-cache template failed', error);
  });
}

async function downloadTemplate(id) {
  const record = state.templateItems.find((x) => x.id === id);
  if (!record) { alert('未找到该模板，可能已被删除。'); return; }
  let buffer;
  try {
    buffer = await loadTemplateBufferCached(record);
  } catch (error) {
    alert('下载模板失败：' + (error.message || '未知错误'));
    return;
  }
  const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = record.fileName || `${record.name}.xlsx`;
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

async function downloadBuiltinTemplateExample() {
  let buffer;
  try {
    buffer = await loadBuiltinTemplateBuffer();
  } catch (error) {
    alert('下载模板示例失败：' + (error.message || '未知错误'));
    return;
  }
  const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = 'template.xlsx';
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

async function deleteTemplate(id) {
  const record = state.templateItems.find((x) => x.id === id);
  if (!record) return;
  if (!confirm(`确定要删除项目模板"${record.name}"？该操作不可恢复，所有成员都会看不到这个模板。`)) return;
  try {
    await templateApi.remove(id);
  } catch (error) {
    alert('删除失败：' + (error.message || '未知错误'));
    return;
  }
  if (state.activeProject && state.activeProject.id === id) {
    state.activeProject = null;
    resetAllProcessed();
  }
  state.datasets.forEach((d) => {
    if (d.projectId === id) {
      d.projectId = state.activeProject ? state.activeProject.id : null;
      d.projectName = state.activeProject ? state.activeProject.name : null;
    }
  });
  // v74：模板删除后，本地对应的可编辑源数据一并清理；正在编辑它则退出编辑态
  removeBuilderSource(id);
  if (builderEditing && builderEditing.templateId === id) {
    builderEditing = null;
    renderAutoGenEditHint();
  }
  if (state.templateView === 'detail' && state.templateDetailId === id) {
    state.templateDetailId = null;
    switchTemplateView('list');
  }
  updateSummary();
  renderPreview();
  await refreshTemplateList();
  pruneObsoleteBlobCache();
}

function syncRenamedTemplateLocally(id, trimmed) {
  if (state.activeProject && state.activeProject.id === id) {
    state.activeProject.name = trimmed;
  }
  state.datasets.forEach((d) => {
    if (d.projectId === id) d.projectName = trimmed;
  });
  updateSummary();
}

function deriveTemplateNameFromFile(file) {
  const raw = String((file && file.name) || '').replace(/\.xlsx$/i, '').trim();
  return raw || `模板_${Date.now().toString(36)}`;
}

function closeTemplateRenameModal() {
  state.templateRenameContext = null;
  if (els.templateRenameModal) els.templateRenameModal.classList.add('hidden');
  if (els.templateRenameError) els.templateRenameError.classList.add('hidden');
}

// ---------- v72：新建项目先命名，确认后再展开「新建项目拆解模板」详细信息 ----------
// 这个名字会作为「拆解模板自动生成 → 项目名称」「配置文件生成 → 项目名称」的默认值；
// 平台 / Target、卡位号等其他参数保持为空，只留 placeholder 示例由用户自己填。
let builderProjectName = '';
// v74：当前正在编辑的拆解项目版本（来自项目模板管理的「继续编辑」）
// null 表示这是一次全新的项目；保存时 version = 1，继续编辑后保存则 version + 1
let builderEditing = null;
// v75：配置文件同理，独立一条版本线
let configBuilderEditing = null;

// 当前保存操作的版本号：新建 → 1，继续编辑 → 已保存版本 + 1
// 版本号取「当前编辑版本」和「库里同项目同类产物最大版本」的较大值 +1，
// 免得从旧版本继续编辑时又生成一个已存在的版本号（库里出现两个 v2）
function nextArtifactSaveVersion(kind, editing, projectId) {
  const base = editing ? (Number(editing.version) || 1) : 0;
  let maxSaved = 0;
  (state.templateItems || []).forEach((item) => {
    if (!item || item.kind !== kind) return;
    if (projectId && item.projectId && item.projectId !== projectId) return;
    maxSaved = Math.max(maxSaved, Number(item.version) || 0);
  });
  return Math.max(base, maxSaved) + 1;
}

function nextBuilderSaveVersion() {
  return nextArtifactSaveVersion(TEMPLATE_KIND_DISASSEMBLY, builderEditing, activeBuilderProjectId());
}

function nextConfigSaveVersion() {
  return nextArtifactSaveVersion(TEMPLATE_KIND_CONFIG, configBuilderEditing, activeBuilderProjectId());
}

function renderAutoGenEditHint() {
  const hint = document.getElementById('autoGenEditHint');
  if (!hint) return;
  if (!builderEditing) {
    hint.classList.add('hidden');
    hint.textContent = '';
    return;
  }
  const name = builderEditing.name || builderProjectName || '';
  hint.textContent = '正在编辑「' + name + '」v' + (Number(builderEditing.version) || 1)
    + '，再次保存会生成 v' + nextBuilderSaveVersion() + '（历史版本保留在项目模板管理）';
  hint.classList.remove('hidden');
}

function renderConfigGenEditHint() {
  const hint = document.getElementById('configGenEditHint');
  if (!hint) return;
  if (!configBuilderEditing) {
    hint.classList.add('hidden');
    hint.textContent = '';
    return;
  }
  const name = configBuilderEditing.name || builderProjectName || '';
  hint.textContent = '正在编辑「' + name + '」配置文件 v' + (Number(configBuilderEditing.version) || 1)
    + '，再次保存会生成 v' + nextConfigSaveVersion() + '（历史版本保留在项目模板管理）';
  hint.classList.remove('hidden');
}

// 从「项目模板管理」的拆解模板回到编辑区：还原名称、通道行、生成参数
function resumeBuilderFromTemplate(templateId) {
  const source = getBuilderSource(templateId);
  if (!source) {
    alert('这条模板没有可编辑的源数据（可能是直接上传的 xlsx），只能下载或删除。');
    return;
  }
  const record = state.templateItems.find((x) => x.id === templateId) || null;
  const version = Number(source.version) || (record ? Number(record.version) || 1 : 1);
  const artifact = source.artifact === TEMPLATE_KIND_CONFIG ? TEMPLATE_KIND_CONFIG : TEMPLATE_KIND_DISASSEMBLY;
  // v81：项目改过名的话，继续编辑跟着「当前项目名」走，不能被记录里的旧名字改回去
  const projectId = source.projectId || (record && record.projectId) || '';
  const projectsStore = readBuilderProjectsStore();
  const localProject = projectId && projectsStore.items[projectId] ? projectsStore.items[projectId] : null;
  const name = (localProject && localProject.name) || source.name || (record && record.name) || '';
  // 先把当前项目存起来，再切换编辑上下文，避免把目标项目的状态写进上一个项目
  snapshotActiveBuilderProject();
  builderProjectName = name;
  if (artifact === TEMPLATE_KIND_CONFIG) {
    builderEditing = null;
    configBuilderEditing = {
      templateId: templateId,
      version: version,
      rootId: source.rootId || templateId,
      name: name,
    };
  } else {
    configBuilderEditing = null;
    builderEditing = {
      templateId: templateId,
      version: version,
      rootId: source.rootId || templateId,
      name: name,
    };
  }
  // v76：归属到同一个项目文件夹，后续保存继续沿用该项目的 projectId
  adoptBuilderProject(
    projectId,
    name,
    source,
    artifact,
    artifact === TEMPLATE_KIND_CONFIG ? configBuilderEditing : builderEditing,
  );
  const loadConfig = Object.assign({}, source.config || {});
  if (name) loadConfig.project = name;
  window.dispatchEvent(new CustomEvent('builder-project-load', {
    detail: {
      name: name,
      channels: source.channels || [],
      config: loadConfig,
      version: version,
      artifact: artifact,
    },
  }));
  renderAutoGenEditHint();
  renderConfigGenEditHint();
  const disclosure = document.getElementById('templateBuilderDisclosure');
  if (disclosure) {
    disclosure.open = true;
    const anchor = artifact === TEMPLATE_KIND_CONFIG
      ? document.getElementById('configGenTitle')
      : document.getElementById('autoGenTitle');
    (anchor || disclosure).scrollIntoView({ behavior: 'smooth', block: 'start' });
  }
  if (state.templateView === 'detail') switchTemplateView('list');
}

function openBuilderNameModal() {
  const modal = document.getElementById('builderNameModal');
  const input = document.getElementById('builderNameInput');
  const error = document.getElementById('builderNameError');
  if (!modal) return;
  if (input) {
    input.value = '';
    input.classList.remove('is-invalid');
  }
  if (error) error.classList.add('hidden');
  modal.classList.remove('hidden');
  setTimeout(() => { if (input) input.focus({ preventScroll: true }); }, 30);
}

function closeBuilderNameModal() {
  const modal = document.getElementById('builderNameModal');
  if (modal) modal.classList.add('hidden');
}

function applyBuilderProjectName(name) {
  const clean = String(name == null ? '' : name).trim();
  if (!clean) return;
  // v76：先把「上一个项目」以它自己的名称 / 通道 / 配置 / 编辑上下文存好，
  // 再切换到新项目，避免把新项目的名称写进旧项目（多项目并存）——顺序不能换。
  snapshotActiveBuilderProject();
  builderProjectName = clean;
  // v74：走命名弹窗就是一次全新项目，清掉「继续编辑」上下文，保存从 v1 开始
  builderEditing = null;
  configBuilderEditing = null;
  renderAutoGenEditHint();
  renderConfigGenEditHint();
  // v76：登记成一个独立项目，支持多项目并存
  registerNewBuilderProject(clean);
  // 拆解模板自动生成：项目名称默认 = 新项目名
  const autoInput = document.getElementById('autoGenProjectName');
  if (autoInput) {
    autoInput.value = clean;
    autoInput.dispatchEvent(new Event('input', { bubbles: true }));
  }
  // 配置文件生成：项目名称默认 = 新项目名；平台 / 卡位号清空，只展示 placeholder 示例
  const projectInput = document.getElementById('configGenProject');
  if (projectInput) {
    projectInput.value = clean;
    projectInput.dispatchEvent(new Event('input', { bubbles: true }));
  }
  const platformInput = document.getElementById('configGenPlatform');
  if (platformInput) {
    platformInput.value = '';
    platformInput.dispatchEvent(new Event('input', { bubbles: true }));
  }
  Array.from(document.querySelectorAll('#configGenSerialFields input[data-chip]')).forEach((input) => {
    if (input.value === '') return;
    input.value = '';
    input.dispatchEvent(new Event('input', { bubbles: true }));
  });
  // 新项目不继承上一个项目的生成结果 / 缓存：各区块收到事件后自行清空卡片、徽标与通道缓存
  window.dispatchEvent(new CustomEvent('builder-project-change', { detail: { name: clean, resetChannels: true } }));
}

function submitBuilderName() {
  const input = document.getElementById('builderNameInput');
  const error = document.getElementById('builderNameError');
  const name = String((input && input.value) || '').trim();
  if (!name) {
    if (error) error.classList.remove('hidden');
    if (input) {
      input.classList.add('is-invalid');
      input.focus({ preventScroll: true });
    }
    return;
  }
  if (error) error.classList.add('hidden');
  if (input) input.classList.remove('is-invalid');
  applyBuilderProjectName(name);
  closeBuilderNameModal();
  const disclosure = document.getElementById('templateBuilderDisclosure');
  if (disclosure) {
    disclosure.open = true;
    const section = disclosure.querySelector('.template-builder-collapsible-body') || disclosure;
    try { section.scrollIntoView({ block: 'start', behavior: 'smooth' }); } catch { section.scrollIntoView(); }
  }
}

function openTemplateRenameModal({ id, currentName, afterUpload = false, fileName = '' }) {
  state.templateRenameContext = { id, afterUpload, fileName };
  if (els.templateRenameDesc) {
    els.templateRenameDesc.textContent = afterUpload
      ? `模板文件已上传成功${fileName ? `（${fileName}）` : ''}，请现在补充项目名称，方便后续选择和管理。`
      : '请输入新的模板名称。';
  }
  if (els.templateRenameInput) {
    els.templateRenameInput.value = currentName || '';
  }
  if (els.templateRenameError) els.templateRenameError.classList.add('hidden');
  if (els.templateRenameModal) els.templateRenameModal.classList.remove('hidden');
  requestAnimationFrame(() => {
    if (els.templateRenameInput) {
      els.templateRenameInput.focus();
      els.templateRenameInput.select();
    }
  });
}

async function submitTemplateRenameModal() {
  const ctx = state.templateRenameContext;
  if (!ctx) return;
  const id = ctx.id;
  const value = (els.templateRenameInput && els.templateRenameInput.value || '').trim();
  if (!value) {
    if (els.templateRenameError) els.templateRenameError.classList.remove('hidden');
    return;
  }
  const record = state.templateItems.find((x) => x.id === id);
  if (record && value === record.name) {
    closeTemplateRenameModal();
    return;
  }
  try {
    await templateApi.update(id, { name: value });
  } catch (error) {
    alert('重命名失败：' + (error.message || '未知错误'));
    return;
  }
  syncRenamedTemplateLocally(id, value);
  await refreshTemplateList();
  state.templateDetailId = id;
  switchTemplateView('detail');
  closeTemplateRenameModal();
}

async function renameTemplate(id) {
  const record = state.templateItems.find((x) => x.id === id);
  if (!record) { alert('未找到该模板，可能已被删除。'); return; }
  openTemplateRenameModal({ id, currentName: record.name, afterUpload: false, fileName: record.fileName });
}

// Kept for backward compatibility. The signature (file, projectName) is
// preserved but the implementation now goes through the backend.
async function saveTemplate(file, projectName, opts = {}) {
  const record = opts.replaceId
    ? await templateApi.update(opts.replaceId, { file, name: projectName, fileName: file.name })
    : await templateApi.upload({
      file,
      name: projectName,
      fileName: file.name,
      version: opts.version,
      kind: opts.kind,
      projectId: opts.projectId,
    });
  return {
    id: record.id,
    name: record.name,
    fileName: record.fileName,
    size: Number(record.sizeBytes || 0),
    version: Number(record.version || 1),
    updatedAt: record.updatedAt ? Date.parse(record.updatedAt) : Date.now(),
  };
}

// ---------- Upload handlers ----------
function handleTemplateFile(file, opts = {}) {
  if (!file) return;
  if (!state.isAdmin && !state.serverIsAdmin) { alert('只有管理员可以上传模板文件，请先登录管理员。'); return; }
  if (!file.name.toLowerCase().endsWith('.xlsx')) { alert('只支持上传 .xlsx 模板文件。'); return; }
  let projectName;
  let shouldPromptRenameAfterUpload = false;
  if (opts.replaceId) {
    const existing = state.templateItems.find((x) => x.id === opts.replaceId);
    projectName = existing ? existing.name : '';
  } else {
    projectName = (els.projectNameInput.value || '').trim();
    if (!projectName) {
      projectName = deriveTemplateNameFromFile(file);
      shouldPromptRenameAfterUpload = true;
    }
  }
  saveTemplate(file, projectName, opts).then(async (record) => {
    // Prime the local cache with the just-uploaded buffer to avoid a redundant download.
    try {
      const buffer = await file.arrayBuffer();
      await dbPut({
        id: templateCacheKey(record.id, record.version),
        templateId: record.id,
        name: record.name,
        fileName: record.fileName,
        version: record.version,
        size: buffer.byteLength,
        updatedAt: record.updatedAt,
        buffer,
      });
      await pruneStaleBlobCacheForTemplate(record.id, record.version);
    } catch (e) { /* cache warm-up failure is non-fatal */ }

    state.activeProject = Object.assign({}, record);
    applyDefaultProjectToDatasets(record);
    resetAllProcessed();
    if (els.projectNameInput) els.projectNameInput.value = '';
    updateSummary();
    renderPreview();
    await refreshTemplateList();
    state.templateDetailId = record.id;
    switchTemplateView('detail');
    if (shouldPromptRenameAfterUpload) {
      openTemplateRenameModal({ id: record.id, currentName: record.name, afterUpload: true, fileName: file.name });
    }
  }).catch((error) => {
    console.error(error);
    if (error && error.status === 403) {
      alert('后端拒绝了此操作：您不在管理员白名单中。');
    } else if (error && error.status === 401) {
      alert('未登录或身份识别失败，请刷新页面重试。');
    } else {
      alert('保存模板失败：' + (error.message || '未知错误'));
    }
  });
}

// ---------- Batch CSV upload ----------
function handleCsvFiles(fileList) {
  const files = Array.from(fileList || []).filter((f) => f && f.name.toLowerCase().endsWith('.csv'));
  if (!files.length) { alert('请选择 .csv 格式文件。'); return; }
  if (files.length > BATCH_MAX) { alert(`一次最多批量上传 ${BATCH_MAX} 个 CSV 文件。`); return; }

  const results = new Array(files.length);
  let pending = files.length;
  let hadError = false;

  files.forEach((file, i) => {
    const reader = new FileReader();
    reader.onload = () => {
      try {
        const rows = parseCsvText(reader.result);
        const d = detectHeaderRow(rows);
        results[i] = {
          id: genDatasetId(),
          fileName: file.name,
          csvRows: rows,
          csvHeaderRowIndex: d.headerRowIndex,
          csvDataStartRow: d.dataStartRow,
          processedRows: [],
          processedMerges: [],
          workbookBlob: null,
          // Each dataset carries its own project association. Initialize it from
          // the currently selected global project (acts as the default), but it
          // can be overridden per-file later via the per-file project dropdown.
          projectId: state.activeProject ? state.activeProject.id : null,
          projectName: state.activeProject ? state.activeProject.name : null,
        };
      } catch (error) {
        console.error(error);
        hadError = true;
        alert(`CSV「${file.name}」读取失败，已跳过。`);
      }
      pending -= 1;
      if (pending === 0) finalizeBatch(results.filter(Boolean), hadError);
    };
    reader.onerror = () => {
      hadError = true;
      pending -= 1;
      if (pending === 0) finalizeBatch(results.filter(Boolean), hadError);
    };
    reader.readAsText(file, 'utf-8');
  });
}

function finalizeBatch(newDatasets) {
  if (!newDatasets.length) return;
  // Replace the current working set with the newly uploaded batch.
  // Compare snapshots are preserved so cross-project comparisons keep working.
  state.datasets = newDatasets;
  state.activeDatasetId = newDatasets[0].id;
  syncActiveDatasetToState();

  state.csvSearchKeyword = '';
  state.csvSearchMode = 'manual';
  state.csvMatchedCols = [];
  state.csvChartSelectedCols = [];
  clearChart();
  if (els.csvColSearch) els.csvColSearch.value = '';

  updateMatchInfoAndPicker();
  updateSummary();
  renderPreview();
}

// ---------- Excel processing ----------
// Loads an .xlsx template workbook. When `projectId` is provided the template
// is resolved from `state.templateItems` (server-authoritative list) and its
// binary loaded from IndexedDB cache or the backend. When omitted it falls back
// to the currently active project.
async function loadTemplateWorkbook(projectId) {
  let record;
  if (projectId) {
    record = state.templateItems.find((x) => x.id === projectId) || null;
    if (!record && state.activeProject && state.activeProject.id === projectId) {
      record = state.activeProject;
    }
    if (!record) throw new Error('该文件所选的项目模板已不存在，请重新选择模板。');
  } else {
    if (!state.activeProject) throw new Error('请先选择或上传项目模板。');
    const fresh = state.templateItems.find((x) => x.id === state.activeProject.id);
    record = fresh || state.activeProject;
  }
  const buffer = await loadTemplateBufferCached(record);
  if (state.activeProject && state.activeProject.id === record.id) {
    state.activeProject.buffer = buffer;
    state.activeProject.version = record.version;
  }
  return XlsxPopulate.fromDataAsync(buffer.slice(0));
}
function createBlankMatrix(rowCount, colCount) {
  return Array.from({ length: rowCount }, () => Array(colCount).fill(''));
}
function padRowsInPlace(rows, maxCols) {
  rows.forEach((row) => { while (row.length < maxCols) row.push(''); });
  return rows;
}
function toCellValue(raw) {
  if (raw === null || raw === undefined) return '';
  if (typeof raw === 'number') return raw;
  const s = String(raw);
  const trimmed = s.trim();
  if (trimmed === '') return s;
  if (NUMERIC_RE.test(trimmed)) {
    const n = Number(trimmed);
    if (Number.isFinite(n)) return n;
  }
  return s;
}
function waitForNextFrame() {
  return new Promise((resolve) => {
    if (typeof requestAnimationFrame === 'function') requestAnimationFrame(() => resolve());
    else setTimeout(resolve, 0);
  });
}
async function clearSheetRange(sheet, startRow, startCol, endRow, endCol) {
  if (endRow < startRow || endCol < startCol) return;
  const colCount = endCol - startCol + 1;
  let batchCount = 0;
  for (let row = startRow; row <= endRow; row += WRITE_BATCH_SIZE) {
    const batchEndRow = Math.min(endRow, row + WRITE_BATCH_SIZE - 1);
    sheet.range(row, startCol, batchEndRow, endCol).value(createBlankMatrix(batchEndRow - row + 1, colCount));
    batchCount += 1;
    if (batchCount % UI_YIELD_EVERY_BATCHES === 0) await waitForNextFrame();
  }
}
async function clearTrailingSheetValues(sheet, rowCount, colCount) {
  const usedRange = sheet.usedRange();
  if (!usedRange) return;
  const usedEndRow = usedRange.endCell().rowNumber();
  const usedEndCol = usedRange.endCell().columnNumber();
  if (!rowCount || !colCount) { await clearSheetRange(sheet, 1, 1, usedEndRow, usedEndCol); return; }
  if (usedEndRow > rowCount) await clearSheetRange(sheet, rowCount + 1, 1, usedEndRow, usedEndCol);
  if (usedEndCol > colCount) await clearSheetRange(sheet, 1, colCount + 1, Math.min(rowCount, usedEndRow), usedEndCol);
}
async function writeCsvRowsToSheet(sheet, rows, onProgress) {
  const rowCount = rows.length;
  const maxCols = getColCount(rows);
  await clearTrailingSheetValues(sheet, rowCount, maxCols);
  if (!rowCount || !maxCols) return;
  padRowsInPlace(rows, maxCols);
  // Pre-convert all values upfront for better performance
  const converted = new Array(rowCount);
  for (let i = 0; i < rowCount; i++) {
    const row = rows[i];
    const out = new Array(maxCols);
    for (let j = 0; j < maxCols; j++) out[j] = toCellValue(row[j]);
    converted[i] = out;
  }
  const totalBatches = Math.ceil(rowCount / WRITE_BATCH_SIZE);
  let batchCount = 0;
  for (let start = 0; start < rowCount; start += WRITE_BATCH_SIZE) {
    const end = Math.min(start + WRITE_BATCH_SIZE, rowCount);
    const chunk = converted.slice(start, end);
    sheet.range(start + 1, 1, end, maxCols).value(chunk);
    batchCount += 1;
    if (onProgress) onProgress(batchCount / totalBatches);
    if (batchCount % UI_YIELD_EVERY_BATCHES === 0 || batchCount === totalBatches) await waitForNextFrame();
  }
}
function readSheetRows(sheet, maxRows = 200, maxCols = 60, valueOverrides = null) {
  const usedRange = sheet.usedRange();
  const rows = [];
  if (!usedRange) return { rows, merges: [] };
  const endRow = Math.min(usedRange.endCell().rowNumber(), maxRows);
  const endCol = Math.min(usedRange.endCell().columnNumber(), maxCols);
  for (let row = 1; row <= endRow; row += 1) {
    const cur = [];
    let hasValue = false;
    for (let col = 1; col <= endCol; col += 1) {
      const overrideKey = `${row},${col}`;
      const rawValue = valueOverrides && Object.prototype.hasOwnProperty.call(valueOverrides, overrideKey)
        ? valueOverrides[overrideKey]
        : sheet.cell(row, col).value();
      const value = normalizeCellValue(rawValue);
      if (value !== null && value !== undefined && String(value) !== '') hasValue = true;
      cur.push(value === undefined ? null : value);
    }
    if (hasValue || rows.length > 0) rows.push(cur);
  }
  const merges = [];
  try {
    const mc = sheet._mergeCells || sheet.mergeCells || {};
    const keys = Object.keys(mc || {});
    for (const key of keys) {
      const m = key.match(/^([A-Za-z]+)(\d+):([A-Za-z]+)(\d+)$/);
      if (!m) continue;
      const sc = colLetterToIndex(m[1]);
      const sr = parseInt(m[2], 10) - 1;
      const ec = colLetterToIndex(m[3]);
      const er = parseInt(m[4], 10) - 1;
      if (sr > endRow - 1) continue;
      merges.push({ startRow: sr, startCol: sc, endRow: Math.min(er, endRow - 1), endCol: ec });
    }
  } catch { console.warn('无法读取合并单元格'); }
  return { rows, merges };
}

function toFiniteNumber(value) {
  if (typeof value === 'number') return Number.isFinite(value) ? value : NaN;
  if (typeof value === 'string' && NUMERIC_RE.test(value.trim())) {
    const parsed = Number(value.trim());
    return Number.isFinite(parsed) ? parsed : NaN;
  }
  return NaN;
}

function normalizeLookupKey(value) {
  const normalized = normalizeCellValue(value);
  return normalized === undefined || normalized === null ? '' : String(normalized).trim().toUpperCase();
}

// 找到 QEPM 原始数据里真正的通道表头行：优先在前 12 行内找一行含
// 「通道名_V / _I / _P」后缀列最多的行；找不到时退回模板约定的第 3 行。
function locateQepmHeaderRow(csvRows) {
  const rows = Array.isArray(csvRows) ? csvRows : [];
  const limit = Math.min(rows.length, 12);
  let best = null;
  for (let r = 0; r < limit; r += 1) {
    const row = rows[r] || [];
    let hits = 0;
    for (let c = 0; c < row.length; c += 1) {
      const h = String(row[c] == null ? '' : row[c]).trim().toUpperCase();
      if (h.length > 2 && /_(V|I|P)$/.test(h)) hits += 1;
    }
    if (hits > 0 && (!best || hits > best.hits)) best = { rowIndex: r, hits };
  }
  return best ? { rowIndex: best.rowIndex, detected: true } : { rowIndex: QEPM_HEADER_ROW_INDEX, detected: false };
}

// 对齐上传 CSV 到模板 6-QEPM原始数据 约定布局：第 3 行通道表头、第 4 行 EPM 映射、
// 第 5 行起为数据。这样 5-测试原始数据 的 AVERAGE（B5:B100000）与 3 表的 HLOOKUP
// 在导出的 Excel 里也能对上；已是标准布局（表头就在下标 2 且下一行是 EPM/空行）时原样返回。
function isBlankCsvRow(row) {
  if (!Array.isArray(row)) return true;
  for (let i = 0; i < row.length; i += 1) {
    if (row[i] !== null && row[i] !== undefined && String(row[i]).trim() !== '') return false;
  }
  return true;
}

function isQepmEpmRow(row) {
  if (!Array.isArray(row) || !row.length) return false;
  let cells = 0;
  let hits = 0;
  for (let i = 0; i < row.length; i += 1) {
    const text = String(row[i] == null ? '' : row[i]).trim();
    if (!text) continue;
    cells += 1;
    if (/^EPM\d+/i.test(text)) hits += 1;
  }
  return hits > 0 && hits * 2 >= Math.max(1, cells);
}

function alignCsvRowsForTemplate(csvRows) {
  const rows = Array.isArray(csvRows) ? csvRows : [];
  const info = locateQepmHeaderRow(rows);
  if (!info.detected) return rows;
  if (info.rowIndex === QEPM_HEADER_ROW_INDEX) {
    const next = rows[QEPM_HEADER_ROW_INDEX + 1];
    if (!next || isBlankCsvRow(next) || isQepmEpmRow(next)) return rows;
    // 表头在约定行但缺少 EPM 映射行：补一个空行，数据从第 5 行（下标 4）开始
  }
  const header = rows[info.rowIndex] || [];
  let rest = rows.slice(info.rowIndex + 1);
  let epmRow = null;
  if (rest.length && isQepmEpmRow(rest[0])) {
    epmRow = rest[0];
    rest = rest.slice(1);
  }
  const aligned = [];
  for (let i = 0; i < QEPM_HEADER_ROW_INDEX; i += 1) aligned.push([]);
  aligned.push(header.slice());
  aligned.push(epmRow ? epmRow.slice() : []);
  rest.forEach((row) => aligned.push(row));
  return aligned;
}

// 从写入的 CSV 数据计算「6-QEPM原始数据」每一列的算术平均值（忽略空串与非数值），
// 用于复刻 Sheet5 里的 AVERAGE → Sheet3 里的 HLOOKUP 链路；同时按通道名聚合，
// 供预览校验「模板通道匹配到多少 CSV 数据」。
function computeQepmColumnStats(csvRows) {
  const rows = Array.isArray(csvRows) ? csvRows : [];
  const headerInfo = locateQepmHeaderRow(rows);
  const headerRowIndex = headerInfo.rowIndex;
  const header = rows[headerRowIndex] || [];
  const colCount = header.length;
  const sums = new Array(colCount).fill(0);
  const counts = new Array(colCount).fill(0);
  const total = rows.length;
  const dataStartRowIndex = headerRowIndex + 1;
  for (let i = dataStartRowIndex; i < total; i += 1) {
    const row = rows[i];
    if (!row) continue;
    const n = Math.min(row.length, colCount);
    for (let c = 0; c < n; c += 1) {
      const value = toFiniteNumber(row[c]);
      if (!Number.isFinite(value)) continue;
      sums[c] += value;
      counts[c] += 1;
    }
  }
  const channelMap = new Map();
  for (let c = 0; c < colCount; c += 1) {
    const h = normalizeLookupKey(header[c]);
    if (!h || h.length <= 2) continue;
    const suffix = h.slice(-2);
    if (suffix !== '_V' && suffix !== '_I' && suffix !== '_P') continue;
    const base = h.slice(0, -2);
    if (!base) continue;
    let entry = channelMap.get(base);
    if (!entry) {
      entry = { V: null, I: null, P: null };
      channelMap.set(base, entry);
    }
    entry[suffix.charAt(1)] = counts[c] > 0 ? sums[c] / counts[c] : null;
  }
  return {
    header,
    sums,
    counts,
    headerRowIndex,
    dataStartRowIndex,
    headerDetected: headerInfo.detected,
    channelMap,
  };
}

function averageForChannelSuffix(stats, channel, suffix) {
  const key = normalizeLookupKey(channel);
  if (!key) return null;
  const entry = stats && stats.channelMap ? stats.channelMap.get(key) : null;
  if (entry) {
    const slot = String(suffix || '').toUpperCase().replace(/^_/, '');
    const value = entry[slot];
    return typeof value === 'number' ? value : null;
  }
  const target = `${key}${String(suffix || '').toUpperCase()}`;
  const { header, sums, counts } = stats;
  for (let c = 0; c < header.length; c += 1) {
    const h = normalizeLookupKey(header[c]);
    if (h && h.endsWith(target)) return counts[c] > 0 ? sums[c] / counts[c] : null;
  }
  return null;
}

function readSheetCellText(sheet, row, col) {
  if (!sheet || !row || !col) return '';
  return String(normalizeCellValue(sheet.cell(row, col).value()) || '').trim();
}

function colLettersToNumber(letters) {
  const s = String(letters || '').toUpperCase().replace(/[^A-Z]/g, '');
  if (!s) return -1;
  let result = 0;
  for (let i = 0; i < s.length; i += 1) result = result * 26 + (s.charCodeAt(i) - 64);
  return result;
}

function previewFallbackCols() {
  return {
    channelCol: COL_L_CHANNEL,
    vavgCol: COL_M_VAVG,
    iavgCol: COL_N_IAVG,
    pavgCol: COL_O_PAVG,
    dcdcKeyCol: COL_P_DCDC_NAME,
    dcdcEffCol: COL_Q_DCDC_EFF,
    ldoKeyCol: COL_R_LDO_NAME,
    ldoEffCol: COL_S_LDO_EFF,
    totalEffCol: COL_T_TOTAL_EFF,
    powerAtVbattCol: COL_U_PWR_VBATT,
    includeInSumCol: COL_V_INCLUDE_SUM,
    powerInSumCol: COL_W_POWER_IN_SUM,
    qcCol: 11,
    netMinusCol: 8,
  };
}

// 表头文案归一化：去空白/下划线、全角括号转半角、转小写。
// 用来按文案（而不是易受有无「=」、$ 绝对引用、_xlfn. 包装影响的公式串）定位列。
function normalizePreviewHeader(value) {
  return String(value == null ? '' : value)
    .replace(/\u00a0/g, ' ')
    .replace(/\s+/g, '')
    .replace(/[（）]/g, (m) => (m === '（' ? '(' : ')'))
    .replace(/_/g, '')
    .toLowerCase();
}

function readPreviewCellText(sheet, row, col) {
  if (!sheet || !row || !col) return '';
  try {
    const cell = sheet.cell(row, col);
    const value = cell.value();
    if (value === null || value === undefined) return '';
    return String(value).trim();
  } catch {
    return '';
  }
}

// 3_功耗采集数据表 的列定位：先按表头文案（模块…QC、QEPM 通道、Vavg/Iavg/Pavg、
// DCDC/LDO、Total Efficiency、Power @VBATT、Include in Sum?、Power in Sum），
// 再用公式兜底。兼容内置旧模板（24 列，含 NI 列）与生成器新模板（23 列，无 NI 列）。
function detectPreviewColumnHeaders(previewSheet, endRow, endCol) {
  const found = {};
  const maxRow = Math.min(endRow, 6);
  const maxCol = Math.min(endCol, 40);
  const consider = (col, raw) => {
    const text = normalizePreviewHeader(raw);
    if (!text || text.length > 40) return;
    if (found.channelCol === undefined && text.indexOf('qepm') !== -1 && (text.indexOf('通道编号') !== -1 || text.indexOf('通道') !== -1)) {
      found.channelCol = col;
    }
    if (found.qcCol === undefined && (text === '采样通道qc' || text === 'qc' || text === 'qc通道')) found.qcCol = col;
    if (found.netMinusCol === undefined && (text === '采样通道net-' || text === 'net-' || text === 'net−' || text === '采样通道net−')) found.netMinusCol = col;
    if (found.vavgCol === undefined && (text === 'vavg(v)' || text === 'vavg' || text === 'vavg(ma)')) found.vavgCol = col;
    if (found.iavgCol === undefined && (text === 'iavg(ma)' || text === 'iavg' || text === 'iavg(a)')) found.iavgCol = col;
    if (found.pavgCol === undefined && (text === 'pavg(mw)' || text === 'pavg' || text === 'pavg(w)')) found.pavgCol = col;
    if (found.dcdcKeyCol === undefined && (text === 'dcdc' || text.indexOf('输入电源-1级dcdc') !== -1)) found.dcdcKeyCol = col;
    if (found.ldoKeyCol === undefined && (text === 'ldo' || text.indexOf('输入电源-2级ldo') !== -1)) found.ldoKeyCol = col;
    if (found.totalEffCol === undefined && text.indexOf('totalefficiency') !== -1) found.totalEffCol = col;
    if (found.powerAtVbattCol === undefined && (text.indexOf('power@vbatt') !== -1 || (text.indexOf('power') !== -1 && text.indexOf('vbatt') !== -1))) found.powerAtVbattCol = col;
    if (found.includeInSumCol === undefined && text.indexOf('includeinsum') !== -1) found.includeInSumCol = col;
    if (found.powerInSumCol === undefined && text.indexOf('powerinsum') !== -1) found.powerInSumCol = col;
  };
  for (let r = 1; r <= maxRow; r += 1) {
    for (let c = 1; c <= maxCol; c += 1) consider(c, readPreviewCellText(previewSheet, r, c));
  }
  if (found.dcdcKeyCol !== undefined && found.dcdcEffCol === undefined) found.dcdcEffCol = found.dcdcKeyCol + 1;
  if (found.ldoKeyCol !== undefined && found.ldoEffCol === undefined) found.ldoEffCol = found.ldoKeyCol + 1;
  return found;
}

// xlsx-populate 的 cell.formula() 不带前导「=」，旧实现直接 charAt(0)==='=' 过滤，
// 导致所有公式被跳过、列探测永远退回错位的常量。这里统一补上「=」。
function readPreviewFormula(sheet, row, col) {
  if (!sheet || !row || !col) return '';
  try {
    const formula = sheet.cell(row, col).formula();
    if (typeof formula !== 'string') return '';
    const trimmed = formula.trim();
    if (!trimmed) return '';
    return trimmed.charAt(0) === '=' ? trimmed : `=${trimmed}`;
  } catch {
    return '';
  }
}

function detectPreviewFormulaColumns(previewSheet) {
  const usedRange = previewSheet.usedRange();
  if (!usedRange) return previewFallbackCols();
  const endRow = Math.min(usedRange.endCell().rowNumber(), 40);
  const endCol = Math.min(usedRange.endCell().columnNumber(), 60);
  const headerCols = detectPreviewColumnHeaders(previewSheet, endRow, endCol);
  const info = Object.assign(previewFallbackCols(), headerCols);
  const locked = new Set(Object.keys(headerCols));
  let foundFormula = false;

  const setIfUnset = (key, value) => {
    if (value === undefined || value === null || value < 1) return;
    if (locked.has(key) && info[key] !== undefined) return;
    info[key] = value;
    foundFormula = true;
  };

  for (let r = 3; r <= endRow; r += 1) {
    for (let c = 1; c <= endCol; c += 1) {
      const formula = readPreviewFormula(previewSheet, r, c);
      if (!formula) continue;

      let match = formula.match(/HLOOKUP\(\s*"\*"\s*&\s*\$?([A-Z]+)\$?\d+\s*&\s*"_V"/i);
      if (match) {
        setIfUnset('vavgCol', c);
        setIfUnset('channelCol', colLettersToNumber(match[1]));
        continue;
      }
      match = formula.match(/HLOOKUP\(\s*"\*"\s*&\s*\$?([A-Z]+)\$?\d+\s*&\s*"_I"/i);
      if (match) {
        setIfUnset('iavgCol', c);
        setIfUnset('channelCol', colLettersToNumber(match[1]));
        continue;
      }
      match = formula.match(/HLOOKUP\(\s*"\*"\s*&\s*\$?([A-Z]+)\$?\d+\s*&\s*"_P"/i);
      if (match) {
        setIfUnset('pavgCol', c);
        setIfUnset('channelCol', colLettersToNumber(match[1]));
        continue;
      }
      match = formula.match(/VLOOKUP\(\s*\$?([A-Z]+)\$?\d+\s*,\s*'2_电源信息表'!\$B\$\d+:\$M\$\d+\s*,\s*12\s*,\s*FALSE\s*\)/i);
      if (match) {
        setIfUnset('dcdcEffCol', c);
        setIfUnset('dcdcKeyCol', colLettersToNumber(match[1]));
        continue;
      }
      match = formula.match(/VLOOKUP\(\s*\$?([A-Z]+)\$?\d+\s*,\s*'2_电源信息表'!\$B\$\d+:\$[IM]\$\d+\s*,\s*(8|12)\s*,\s*FALSE\s*\)/i);
      if (match) {
        setIfUnset('ldoEffCol', c);
        setIfUnset('ldoKeyCol', colLettersToNumber(match[1]));
        continue;
      }
      match = formula.match(/^=\$?([A-Z]+)\$?\d+\s*\*\s*\$?([A-Z]+)\$?\d+$/i);
      if (match) {
        setIfUnset('totalEffCol', c);
        continue;
      }
      match = formula.match(/^=(?:IFERROR\(\s*)?\$?([A-Z]+)\$?\d+\s*\/\s*\$?([A-Z]+)\$?\d+(?:\s*,\s*0\s*\))?$/i);
      if (match) {
        const numeratorCol = colLettersToNumber(match[1]);
        const denominatorCol = colLettersToNumber(match[2]);
        if (numeratorCol > 0 && denominatorCol > 0 && !locked.has('powerAtVbattCol')) {
          info.powerAtVbattCol = c;
          info.totalEffCol = denominatorCol;
          foundFormula = true;
        }
        continue;
      }
      match = formula.match(/^=IF\(\s*\$?([A-Z]+)\$?\d+\s*=\s*"Y"\s*,\s*\$?([A-Z]+)\$?\d+\s*,\s*0\s*\)$/i);
      if (match) {
        if (!locked.has('powerInSumCol')) {
          info.powerInSumCol = c;
          info.includeInSumCol = colLettersToNumber(match[1]);
          info.powerAtVbattCol = colLettersToNumber(match[2]);
          foundFormula = true;
        }
      }
    }
  }
  info.__headerDetected = Object.keys(headerCols).length >= 4 && headerCols.vavgCol !== undefined
    && headerCols.iavgCol !== undefined && headerCols.pavgCol !== undefined && headerCols.channelCol !== undefined;
  info.__formulaDetected = foundFormula;
  return info;
}

function buildExactLookupMap(sheet, startRow, endRow, keyCol, valueCol) {
  const map = new Map();
  if (!sheet) return map;
  for (let row = startRow; row <= endRow; row += 1) {
    const key = normalizeLookupKey(sheet.cell(row, keyCol).value());
    if (!key || map.has(key)) continue;
    map.set(key, sheet.cell(row, valueCol).value());
  }
  return map;
}

function interpolateSeries(x, xs, ys) {
  const points = [];
  for (let i = 0; i < xs.length; i += 1) {
    const px = toFiniteNumber(xs[i]);
    const py = toFiniteNumber(ys[i]);
    if (Number.isFinite(px) && Number.isFinite(py)) points.push({ x: px, y: py });
  }
  if (!points.length) return NaN;
  if (points.length === 1) return points[0].y;
  if (!Number.isFinite(x)) return NaN;
  if (x <= points[0].x) return points[0].y;
  for (let i = 1; i < points.length; i += 1) {
    if (x <= points[i].x) {
      const left = points[i - 1];
      const right = points[i];
      if (right.x === left.x) return right.y;
      return left.y + ((x - left.x) / (right.x - left.x)) * (right.y - left.y);
    }
  }
  const left = points[points.length - 2];
  const right = points[points.length - 1];
  if (right.x === left.x) return right.y;
  return left.y + ((x - left.x) / (right.x - left.x)) * (right.y - left.y);
}

// 2_电源信息表 的行位置不写死（内置旧模板与生成器模板的 SMPS/LDO 行数不同）：
// 通过「Efficiency by Load」表头找到负载点行，再找 SMPS 第一行；通过表头里的
// 「LDO」列定位 LDO 数据区。返回空值时预览公式按 0 兜底。
function locatePowerSheetLayout(sheet) {
  const layout = { loadsRow: 0, smpsFirst: 0, smpsLast: 0, ldoFirst: 0, ldoLast: 0 };
  if (!sheet) return layout;
  const used = sheet.usedRange();
  const maxRow = used ? used.endCell().rowNumber() : 200;
  for (let r = 1; r <= Math.min(maxRow, 16); r += 1) {
    for (let c = 1; c <= 14; c += 1) {
      const text = normalizePreviewHeader(readPreviewCellText(sheet, r, c));
      if (text.indexOf('efficiencybyload') === -1) continue;
      layout.loadsRow = r + 1;
      let first = r + 2;
      while (first <= maxRow && !normalizeLookupKey(readPreviewCellText(sheet, first, 2))) first += 1;
      layout.smpsFirst = first;
      let last = first - 1;
      for (let row = first; row <= Math.min(maxRow, first + 80); row += 1) {
        if (normalizeLookupKey(readPreviewCellText(sheet, row, 2))) last = row;
        else if (row > first) break;
      }
      layout.smpsLast = last;
      break;
    }
    if (layout.loadsRow) break;
  }
  for (let r = 1; r <= Math.min(maxRow, 60); r += 1) {
    const text = normalizePreviewHeader(readPreviewCellText(sheet, r, 2));
    if (text !== 'ldo') continue;
    let first = r + 1;
    while (first <= maxRow && !normalizeLookupKey(readPreviewCellText(sheet, first, 2))) first += 1;
    layout.ldoFirst = first;
    let last = first - 1;
    for (let row = first; row <= Math.min(maxRow, first + 80); row += 1) {
      if (normalizeLookupKey(readPreviewCellText(sheet, row, 2))) last = row;
      else if (row > first) break;
    }
    layout.ldoLast = last;
    break;
  }
  return layout;
}

function buildDcdcEfficiencyMap(sheet, currentByRail, layout) {
  const map = new Map();
  if (!sheet) return map;
  const area = layout || locatePowerSheetLayout(sheet);
  const loads = [];
  for (let col = 5; col <= 11; col += 1) loads.push(sheet.cell(area.loadsRow || 7, col).value());
  if (!area.smpsFirst) return map;
  for (let row = area.smpsFirst; row <= area.smpsLast; row += 1) {
    const key = normalizeLookupKey(sheet.cell(row, 2).value());
    if (!key || map.has(key)) continue;
    const efficiencies = [];
    for (let col = 5; col <= 11; col += 1) efficiencies.push(sheet.cell(row, col).value());
    const load = currentByRail[key] || 0;
    let eff = interpolateSeries(load, loads, efficiencies);
    if (!Number.isFinite(eff)) eff = toFiniteNumber(sheet.cell(row, 13).value());
    if (Number.isFinite(eff)) map.set(key, eff);
  }
  return map;
}

// LDO 效率：优先读 2_电源信息表 的缓存值（旧模板），没有缓存值时按 V_Out / V_In 计算
// （生成器产出的模板公式单元格不带缓存值）。
function buildLdoEfficiencyMap(sheet, layout) {
  const map = new Map();
  if (!sheet) return map;
  const area = layout || locatePowerSheetLayout(sheet);
  if (!area.ldoFirst) return map;
  for (let row = area.ldoFirst; row <= area.ldoLast; row += 1) {
    const key = normalizeLookupKey(sheet.cell(row, 2).value());
    if (!key || map.has(key)) continue;
    let eff = toFiniteNumber(sheet.cell(row, 9).value());
    if (!Number.isFinite(eff)) {
      const vIn = toFiniteNumber(sheet.cell(row, 7).value());
      const vOut = toFiniteNumber(sheet.cell(row, 8).value());
      if (Number.isFinite(vIn) && Number.isFinite(vOut) && vIn !== 0) eff = vOut / vIn;
    }
    if (Number.isFinite(eff)) map.set(key, eff);
  }
  return map;
}

// 通道名优先读 3 表里缓存的通道文本；生成器产出的模板公式单元格没有缓存值，
// 此时按生成规则用「采样通道QC」+「采样通道 NET-」拼出通道名（NET- 为空或 '-' 时只用 QC）。
function readPreviewChannelName(sheet, row, cols) {
  const direct = readSheetCellText(sheet, row, cols.channelCol);
  if (direct && direct.indexOf('=') !== 0) return direct;
  const qc = readSheetCellText(sheet, row, cols.qcCol);
  const netMinus = readSheetCellText(sheet, row, cols.netMinusCol);
  if (!qc) return direct;
  if (!netMinus || netMinus === '-' || netMinus === '−') return qc;
  return `${qc}_${netMinus}`;
}

function readTemplateLayoutVersion(workbook) {
  try {
    const cover = workbook.sheet('0-封面');
    if (!cover) return '';
    const used = cover.usedRange();
    if (!used) return '';
    const maxR = Math.min(used.endCell().rowNumber(), 40);
    const maxC = Math.min(used.endCell().columnNumber(), 6);
    for (let r = 1; r <= maxR; r += 1) {
      for (let c = 1; c <= maxC; c += 1) {
        const text = normalizePreviewHeader(readPreviewCellText(cover, r, c));
        if (text !== '模板结构版本' && text !== 'layoutversion') continue;
        const version = readPreviewCellText(cover, r, c + 1);
        if (version) return version;
      }
    }
  } catch { /* ignore */ }
  return '';
}

function buildPreviewValueOverrides(workbook, previewSheet, csvRows) {
  const usedRange = previewSheet.usedRange();
  if (!usedRange) return null;
  const lastRow = usedRange.endCell().rowNumber();
  const stats = computeQepmColumnStats(csvRows);
  const cols = detectPreviewFormulaColumns(previewSheet);
  const overrides = {};
  const rowStates = [];
  const templateChannelSet = new Set();

  // 模板前两行是表头，真实数据从第 3 行开始；这里必须从第 3 行起算，
  // 否则首条数据会落回模板缓存值，表现成“幽灵数据”。
  for (let row = 3; row <= lastRow; row += 1) {
    const vFormula = readPreviewFormula(previewSheet, row, cols.vavgCol);
    if (!vFormula || !/HLOOKUP/i.test(vFormula)) continue;

    const channel = readPreviewChannelName(previewSheet, row, cols);
    const channelKey = normalizeLookupKey(channel);
    if (channelKey && channelKey !== '-' && channelKey !== '−') templateChannelSet.add(channelKey);
    const vAvg = averageForChannelSuffix(stats, channel, '_V');
    const iAvg = averageForChannelSuffix(stats, channel, '_I');
    const pAvg = averageForChannelSuffix(stats, channel, '_P');
    const vVal = vAvg === null ? 0 : vAvg / 1000;
    const iVal = iAvg === null ? 0 : iAvg;
    const pVal = pAvg === null ? 0 : pAvg;

    overrides[`${row},${cols.vavgCol}`] = vVal;
    overrides[`${row},${cols.iavgCol}`] = iVal;
    overrides[`${row},${cols.pavgCol}`] = pVal;
    // 生成器模板的通道列是公式（无缓存值），预览里用解析出的通道名覆盖，避免通道列为空
    if (channel) overrides[`${row},${cols.channelCol}`] = channel;

    rowStates.push({
      row,
      iVal,
      pVal,
      dcdcKey: normalizeLookupKey(readSheetCellText(previewSheet, row, cols.dcdcKeyCol)),
      ldoKey: normalizeLookupKey(readSheetCellText(previewSheet, row, cols.ldoKeyCol)),
      includeInSum: normalizeLookupKey(readSheetCellText(previewSheet, row, cols.includeInSumCol)) === 'Y',
      sFormula: readPreviewFormula(previewSheet, row, cols.ldoEffCol),
    });
  }

  const matched = [];
  const missing = [];
  templateChannelSet.forEach((channelKey) => {
    const entry = stats.channelMap ? stats.channelMap.get(channelKey) : null;
    if (entry && (entry.V !== null || entry.I !== null || entry.P !== null)) matched.push(channelKey);
    else missing.push(channelKey);
  });
  const csvChannelsWithData = [];
  if (stats.channelMap) {
    stats.channelMap.forEach((entry, key) => {
      if (entry && (entry.V !== null || entry.I !== null || entry.P !== null)) csvChannelsWithData.push(key);
    });
  }
  const extraChannels = csvChannelsWithData.filter((key) => !templateChannelSet.has(key));
  const headerColsDetected = !!cols.__headerDetected;
  const structureOk = headerColsDetected || !!cols.__formulaDetected;
  const match = {
    templateChannels: templateChannelSet.size,
    matchedChannels: matched.length,
    missingChannels: missing.length,
    csvChannels: csvChannelsWithData.length,
    extraCsvChannels: extraChannels.length,
    missingSamples: missing.slice(0, 5),
    headerRowIndex: stats.headerRowIndex,
    headerDetected: !!stats.headerDetected,
    headerColsDetected,
    structureOk,
    layoutVersion: readTemplateLayoutVersion(workbook),
  };

  if (!rowStates.length) return { overrides, match };

  const currentByRail = {};
  rowStates.forEach(({ dcdcKey, iVal }) => {
    if (!dcdcKey || dcdcKey === '-') return;
    currentByRail[dcdcKey] = (currentByRail[dcdcKey] || 0) + iVal;
  });

  const powerSheet = workbook.sheet('2_电源信息表');
  const powerLayout = locatePowerSheetLayout(powerSheet);
  const dcdcEffMap = buildDcdcEfficiencyMap(powerSheet, currentByRail, powerLayout);
  const cachedDcdcEffMap = buildExactLookupMap(
    powerSheet,
    powerLayout.smpsFirst || 8,
    powerLayout.smpsLast || 26,
    2,
    13
  );
  const ldoEffMap = buildLdoEfficiencyMap(powerSheet, powerLayout);

  rowStates.forEach(({ row, pVal, dcdcKey, ldoKey, includeInSum, sFormula }) => {
    let qVal;
    if (!dcdcKey) qVal = toFiniteNumber(previewSheet.cell(row, cols.dcdcEffCol).value());
    else if (dcdcKey === '-') qVal = 1;
    else {
      qVal = toFiniteNumber(dcdcEffMap.get(dcdcKey));
      if (!Number.isFinite(qVal)) qVal = toFiniteNumber(cachedDcdcEffMap.get(dcdcKey));
    }
    if (!Number.isFinite(qVal)) qVal = 0;

    let sVal;
    if (!ldoKey) sVal = toFiniteNumber(previewSheet.cell(row, cols.ldoEffCol).value());
    else if (ldoKey === '-') sVal = 1;
    else if (/,\s*12\s*,\s*FALSE\s*\)/i.test(sFormula)) {
      sVal = toFiniteNumber(dcdcEffMap.get(ldoKey));
      if (!Number.isFinite(sVal)) sVal = toFiniteNumber(cachedDcdcEffMap.get(ldoKey));
    } else {
      sVal = toFiniteNumber(ldoEffMap.get(ldoKey));
    }
    if (!Number.isFinite(sVal)) sVal = 0;

    const totalEff = qVal * sVal;
    const powerAtVbatt = Number.isFinite(totalEff) && totalEff !== 0 ? pVal / totalEff : 0;
    const powerInSum = includeInSum ? powerAtVbatt : 0;

    overrides[`${row},${cols.dcdcEffCol}`] = qVal;
    overrides[`${row},${cols.ldoEffCol}`] = sVal;
    overrides[`${row},${cols.totalEffCol}`] = totalEff;
    overrides[`${row},${cols.powerAtVbattCol}`] = powerAtVbatt;
    overrides[`${row},${cols.powerInSumCol}`] = powerInSum;
  });

  return { overrides, match };
}

// 兜底：在 workbook.xml 的 <calcPr> 上设置 fullCalcOnLoad="1"，
// 使 Excel/WPS 打开文件时强制对仍保留的公式做一次全量重算。
function forceFullCalcOnLoad(workbook) {
  try {
    const node = workbook._node;
    if (!node || !Array.isArray(node.children)) return;
    let calcPr = node.children.find((k) => k && k.name === 'calcPr');
    if (!calcPr) {
      calcPr = { name: 'calcPr', attributes: {}, children: [] };
      node.children.push(calcPr);
    }
    if (!calcPr.attributes) calcPr.attributes = {};
    calcPr.attributes.fullCalcOnLoad = 1;
  } catch (e) {
    console.warn('设置 fullCalcOnLoad 失败（不影响主流程）：', e);
  }
}

async function buildDatasetResult(ds, onProgress) {
  // Progress phases: loading=0-10%, writing=10-65%, computing=65-75%, output=75-100%
  if (onProgress) onProgress(2, '加载模板...');
  // Resolve the project template for THIS dataset. Prefer the dataset's own
  // per-file association; fall back to the global active project as the default.
  const projectId = ds.projectId || (state.activeProject ? state.activeProject.id : null);
  if (!projectId) throw new Error(`文件「${ds.fileName}」尚未选择项目模板，请先为其指定项目。`);
  const workbook = await loadTemplateWorkbook(projectId);
  const targetSheet = workbook.sheet(TARGET_SHEET_NAME);
  if (!targetSheet) throw new Error(`模板中未找到工作表：${TARGET_SHEET_NAME}`);
  if (onProgress) onProgress(10, '写入数据...');
  const alignedCsvRows = alignCsvRowsForTemplate(ds.csvRows);
  await writeCsvRowsToSheet(targetSheet, alignedCsvRows, (batchPct) => {
    if (onProgress) onProgress(10 + batchPct * 55, '写入数据...');
  });
  const previewSheet = workbook.sheet(PREVIEW_SHEET_NAME);
  if (!previewSheet) throw new Error(`模板中未找到预览工作表：${PREVIEW_SHEET_NAME}`);
  if (onProgress) onProgress(67, '计算预览结果...');
  await waitForNextFrame();
  const previewResult = buildPreviewValueOverrides(workbook, previewSheet, ds.csvRows);
  const previewValueOverrides = previewResult ? previewResult.overrides : null;
  ds.previewMatch = previewResult ? previewResult.match : null;
  forceFullCalcOnLoad(workbook);
  if (onProgress) onProgress(75, '读取预览...');
  await waitForNextFrame();
  const { rows, merges } = readSheetRows(previewSheet, 200, 60, previewValueOverrides);
  if (onProgress) onProgress(80, '生成文件...');
  await waitForNextFrame();
  ds.workbookBlob = await workbook.outputAsync();
  ds.processedRows = rows;
  ds.processedMerges = merges;
  // Persist the project that was actually used to build this dataset's result.
  ds.projectId = projectId;
  const usedItem = state.templateItems.find((x) => x.id === projectId);
  ds.projectName = usedItem
    ? usedItem.name
    : (state.activeProject && state.activeProject.id === projectId
        ? state.activeProject.name
        : (ds.projectName || '未命名项目'));
  if (onProgress) onProgress(100, '完成');
}
function buildHistoryDatasetPayload(ds) {
  const csvRows = Array.isArray(ds.csvRows) ? ds.csvRows : [];
  const estimatedCsvSize = estimateJsonSize(csvRows);
  const shouldCacheCsvRows = estimatedCsvSize <= HISTORY_CSV_CACHE_LIMIT_BYTES;
  const limitedCsvRows = shouldCacheCsvRows ? csvRows : [];
  return {
    id: ds.id,
    fileName: ds.fileName,
    projectId: ds.projectId,
    projectName: ds.projectName,
    processedRows: (ds.processedRows || []).map((row) => row.slice()),
    processedMerges: (ds.processedMerges || []).map((merge) => ({ ...merge })),
    workbookBlob: ds.workbookBlob,
    csvHeaderRowIndex: ds.csvHeaderRowIndex,
    csvDataStartRow: ds.csvDataStartRow,
    csvRows: limitedCsvRows,
    rawCsvCached: shouldCacheCsvRows,
    rawCsvOmittedReason: shouldCacheCsvRows ? '' : `原始 CSV 估算约 ${formatSize(estimatedCsvSize)}，超过 ${formatSize(HISTORY_CSV_CACHE_LIMIT_BYTES)}，已跳过缓存`,
    csvRowCount: csvRows.length,
    cachedCsvRowCount: shouldCacheCsvRows ? csvRows.length : Math.min(csvRows.length, HISTORY_CSV_ROW_SOFT_LIMIT),
  };
}
function getHistoryCacheSummary(datasets) {
  const skipped = datasets.filter((ds) => !ds.rawCsvCached);
  if (!skipped.length) return '已缓存原始 CSV、结果预览和 XLSX，可直接回溯、预览和下载。';
  const names = skipped.map((ds) => ds.fileName || '未命名文件').join('、');
  return `以下数据因体积过大未缓存原始 CSV：${names}；仍可回溯预览/下载 XLSX，但不能重新绘制波形图。`;
}
async function persistCurrentResultsToHistory(targets) {
  if (!targets.length) return null;
  const historyStoreId = `hs_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
  const datasets = targets.slice(0, BATCH_MAX).map(buildHistoryDatasetPayload);
  const entry = {
    id: historyStoreId,
    createdAt: Date.now(),
    projectId: state.activeProject ? state.activeProject.id : '',
    projectName: state.activeProject ? state.activeProject.name : '未命名项目',
    datasets,
  };
  await saveHistoryEntry(entry);
  return {
    historyStoreId,
    historyCacheSummary: getHistoryCacheSummary(datasets),
  };
}
async function restoreHistoryWorkspace(id) {
  const item = getHistory().find((record) => record.id === id);
  if (!item || !item.historyStoreId) {
    alert('该历史条目没有缓存结果，只能查看留痕信息。');
    return;
  }
  const entry = await getHistoryEntry(item.historyStoreId);
  if (!entry || !Array.isArray(entry.datasets) || !entry.datasets.length) {
    alert('未找到该历史条目的缓存结果，可能已被清理。');
    return;
  }
  const restoredDatasets = entry.datasets.slice(0, BATCH_MAX).map((ds, index) => ({
    id: ds.id || genDatasetId(),
    fileName: ds.fileName,
    csvRows: Array.isArray(ds.csvRows) ? ds.csvRows.map((row) => row.slice()) : [],
    csvHeaderRowIndex: Number.isInteger(ds.csvHeaderRowIndex) ? ds.csvHeaderRowIndex : -1,
    csvDataStartRow: Number.isInteger(ds.csvDataStartRow) ? ds.csvDataStartRow : -1,
    processedRows: (ds.processedRows || []).map((row) => row.slice()),
    processedMerges: (ds.processedMerges || []).map((merge) => ({ ...merge })),
    workbookBlob: ds.workbookBlob || null,
    projectId: ds.projectId || entry.projectId || null,
    projectName: ds.projectName || entry.projectName || '未命名项目',
    rawCsvCached: ds.rawCsvCached !== false,
    rawCsvOmittedReason: ds.rawCsvOmittedReason || '',
    rawCsvMissing: ds.rawCsvCached === false,
    historyRestored: true,
    historyStoreId: entry.id,
    historyDatasetIndex: index,
  }));
  const activeProjectRecord = entry.projectId
    ? (state.templateItems.find((x) => x.id === entry.projectId) || null)
    : null;
  state.activeProject = activeProjectRecord ? Object.assign({}, activeProjectRecord) : (entry.projectId || entry.projectName ? {
    id: entry.projectId || `history_project_${entry.id}`,
    name: entry.projectName || '历史项目',
  } : null);
  state.datasets = restoredDatasets;
  state.activeDatasetId = restoredDatasets[0].id;
  resetCompareGroups();
  state.csvSearchKeyword = '';
  state.csvSearchMode = 'manual';
  state.csvMatchedCols = [];
  state.csvChartSelectedCols = [];
  if (els.csvColSearch) els.csvColSearch.value = '';
  clearChart();
  syncActiveDatasetToState();
  updateMatchInfoAndPicker();
  renderDatasetTabs();
  renderProcessedPreview();
  renderPreview();
  updateCsvFileDisplay();
  updateSummary();
  const missingCsv = restoredDatasets.filter((ds) => ds.rawCsvMissing);
  const prefix = `已回溯到 ${formatDateTime(item.time)} 的历史结果，当前工作区已切换。`;
  if (missingCsv.length) {
    alert(`${prefix}\n\n以下数据未缓存原始 CSV，仅可预览/下载 XLSX，不能重新绘制波形：${missingCsv.map((ds) => ds.fileName).join('、')}`);
  } else {
    alert(prefix);
  }
  scrollToEl(els.processedSection);
}
async function downloadHistoryEntryResults(id) {
  const item = getHistory().find((record) => record.id === id);
  if (!item || !item.historyStoreId) {
    alert('该历史条目没有缓存结果，无法直接下载。');
    return;
  }
  const entry = await getHistoryEntry(item.historyStoreId);
  if (!entry || !Array.isArray(entry.datasets) || !entry.datasets.length) {
    alert('未找到该历史条目的缓存结果，可能已被清理。');
    return;
  }
  for (let i = 0; i < entry.datasets.length; i += 1) {
    const ds = entry.datasets[i];
    if (!ds.workbookBlob) continue;
    downloadBlob(ds.workbookBlob, ds.fileName, ds.projectName || entry.projectName);
    if (entry.datasets.length > 1) await new Promise((resolve) => setTimeout(resolve, 400));
  }
}

async function ensureActiveProcessed() {
  const ds = getActiveDataset();
  if (!ds || !ds.csvRows || !ds.csvRows.length) throw new Error('请先上传 CSV。');
  if (!ds.projectId && !state.activeProject) throw new Error('请先为该文件选择项目模板。');
  if (!ds.processedRows || !ds.processedRows.length || !ds.workbookBlob) {
    await buildDatasetResult(ds);
    syncActiveDatasetToState();
    renderPreview();
    updateSummary();
  }
}

function downloadBlob(blob, sourceFileName, projectName) {
  const pName = projectName || (state.activeProject ? state.activeProject.name : '');
  const projectPart = pName ? `_${pName}` : '';
  const baseName = (sourceFileName || 'qepm_data').replace(/\.csv$/i, '');
  const outputName = `${baseName}${projectPart}_已写入模板.xlsx`;
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = outputName;
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

async function runExport() {
  if (!hasReadyInput()) return;
  const targets = state.datasets.filter((d) => d.csvRows && d.csvRows.length);
  const total = targets.length;
  els.exportBtn.disabled = true;
  els.downloadTip.textContent = '正在基于所选模板处理数据，请稍候。';

  // Show progress bar
  const progressWrap = document.createElement('div');
  progressWrap.className = 'export-progress-wrap';
  progressWrap.innerHTML = `
    <div class="export-progress-bar"><div class="export-progress-fill" style="width:0%"></div></div>
    <div class="export-progress-text">准备中...</div>
  `;
  els.exportBtn.innerHTML = '';
  els.exportBtn.appendChild(progressWrap);

  const fillEl = progressWrap.querySelector('.export-progress-fill');
  const textEl = progressWrap.querySelector('.export-progress-text');

  function setProgress(pct, label) {
    fillEl.style.width = `${Math.min(100, Math.round(pct))}%`;
    textEl.textContent = label || `${Math.round(pct)}%`;
  }

  try {
    for (let i = 0; i < total; i++) {
      const ds = targets[i];
      const baseProgress = (i / total) * 90; // 0-90% for processing
      const sliceSize = 90 / total; // each dataset takes this % of the bar
      setProgress(baseProgress, `处理 ${i + 1}/${total}：${ds.fileName.slice(0, 20)}...`);
      await waitForNextFrame();
      await buildDatasetResult(ds, (innerPct, phase) => {
        const pct = baseProgress + (innerPct / 100) * sliceSize;
        setProgress(pct, `${i + 1}/${total} ${phase || ''} ${Math.round(innerPct)}%`);
      });
      setProgress(baseProgress + sliceSize, `已完成 ${i + 1}/${total}`);
      await waitForNextFrame();
    }
    setProgress(92, '保存历史记录...');
    await waitForNextFrame();
    syncActiveDatasetToState();
    const historyCache = await persistCurrentResultsToHistory(targets);
    await addHistoryEntry({
      action: total > 1 ? `批量结果导出（${total} 组）` : '结果导出',
      fileName: total > 1 ? `${targets[0].fileName} 等 ${total} 个文件` : targets[0].fileName,
      projectName: state.activeProject ? state.activeProject.name : '',
      rowCount: targets.reduce((sum, ds) => sum + getRowCount(ds.csvRows), 0),
      colCount: Math.max(...targets.map((ds) => getColCount(ds.csvRows)), 0),
      datasetCount: total,
      historyStoreId: historyCache ? historyCache.historyStoreId : '',
      historyCacheSummary: historyCache ? historyCache.historyCacheSummary : '',
    });
    setProgress(100, '✓ 导出完成');
    await waitForNextFrame();
    els.mainStatus.textContent = '已生成结果';
    const zeroMatch = targets.filter((ds) => ds.previewMatch
      && ds.previewMatch.templateChannels > 0 && ds.previewMatch.matchedChannels === 0);
    const partialMatch = targets.filter((ds) => ds.previewMatch
      && ds.previewMatch.matchedChannels > 0 && ds.previewMatch.missingChannels > 0);
    let doneTip = total > 1
      ? `已完成 ${total} 组数据处理。已自动打开结果预览，并生成对比区快照。`
      : `已完成处理：CSV 已写入"${TARGET_SHEET_NAME}"，预览取自"${PREVIEW_SHEET_NAME}"。`;
    if (zeroMatch.length) {
      doneTip = `已完成 ${total} 组数据处理，但${zeroMatch.length === total ? '' : `其中 ${zeroMatch.length} 组`}未匹配到任何模板通道（0 匹配），请查看预览上方的黄色提示并核对 CSV 表头。`;
    } else if (partialMatch.length) {
      doneTip += `（${partialMatch.length} 组有部分模板通道在 CSV 中无对应数据，已按 0 处理，详见预览上方提示）`;
    }
    els.downloadTip.textContent = doneTip;
    els.resultActions.classList.remove('hidden');
    els.exportBtn.innerHTML = '<span class="material-symbols-outlined">refresh</span> 重新生成结果';
    renderProcessedPreview();
    scrollToEl(els.processedSection);
    if (state.datasets.length >= 2) {
      replaceCompareSnapshotsWithAllProcessed();
      renderCompareAuto();
      setTimeout(() => scrollToEl(els.compareArea), 180);
    }
    renderPreview();
    updateSummary();
  } catch (error) {
    console.error(error);
    alert(error.message || '处理失败，请稍后重试。');
    els.downloadTip.textContent = '处理失败，请检查项目模板和 CSV。';
    els.exportBtn.innerHTML = '<span class="material-symbols-outlined">play_arrow</span> 结果导出';
  } finally {
    els.exportBtn.disabled = !hasReadyInput();
  }
}

function replaceCompareSnapshotsWithAllProcessed() {
  const done = state.datasets.filter((d) => d.processedRows && d.processedRows.length).slice(0, COMPARE_MAX);
  const group = getDefaultCompareGroup();
  group.snapshots = done.map((ds) => makeSnapshotFromDataset(ds));
  renderCompareArea();
  renderDatasetSelectPanel();
  return done.length;
}
function renderCompareAuto() {
  renderCompareArea();
}
function scrollToPreview() {
  scrollToEl(els.processedSection || document.querySelector('.processed-table'), 'start');
}
async function previewProcessed() {
  try { await ensureActiveProcessed(); scrollToPreview(); }
  catch (error) { console.error(error); alert(error.message || '预览失败，请稍后重试。'); }
}
async function downloadProcessed() {
  els.downloadBtn.disabled = true;
  const original = els.downloadBtn.innerHTML;
  els.downloadBtn.innerHTML = '<span class="material-symbols-outlined animate-spin">progress_activity</span> 正在下载...';
  try {
    await ensureActiveProcessed();
    const ds = getActiveDataset();
    downloadBlob(ds.workbookBlob, ds.fileName, ds.projectName);
    await addHistoryEntry({
      action: '导出下载', fileName: ds.fileName, projectName: ds.projectName,
      rowCount: getRowCount(ds.csvRows), colCount: getColCount(ds.csvRows),
    });
    els.mainStatus.textContent = '导出成功';
  } catch (error) {
    console.error(error);
    alert(error.message || '导出失败，请稍后重试。');
  } finally {
    els.downloadBtn.disabled = false;
    els.downloadBtn.innerHTML = original;
  }
}
async function downloadAllProcessed() {
  const targets = state.datasets.filter((d) => d.csvRows && d.csvRows.length);
  if (!targets.length) return;
  els.downloadAllBtn.disabled = true;
  const original = els.downloadAllBtn.innerHTML;
  try {
    for (let i = 0; i < targets.length; i++) {
      const ds = targets[i];
      els.downloadAllBtn.innerHTML = `<span class="material-symbols-outlined animate-spin">progress_activity</span> 下载中 ${i + 1}/${targets.length}`;
      if (!ds.workbookBlob) await buildDatasetResult(ds);
      downloadBlob(ds.workbookBlob, ds.fileName, ds.projectName);
      await new Promise((r) => setTimeout(r, 400));
    }
    syncActiveDatasetToState();
    await addHistoryEntry({
      action: `批量下载 ${targets.length} 组`, fileName: `${targets.length} 个文件`,
      projectName: state.activeProject ? state.activeProject.name : '', rowCount: 0, colCount: 0,
    });
    els.mainStatus.textContent = '导出成功';
  } catch (error) {
    console.error(error);
    alert(error.message || '批量下载失败，请稍后重试。');
  } finally {
    els.downloadAllBtn.disabled = false;
    els.downloadAllBtn.innerHTML = original;
    renderPreview();
    updateSummary();
  }
}
async function downloadDataset(id) {
  const ds = state.datasets.find((d) => d.id === id);
  if (!ds) return;
  try {
    if (!ds.workbookBlob) {
      if (!ds.projectId && !state.activeProject) { alert('请先为该文件选择项目模板。'); return; }
      await buildDatasetResult(ds);
      syncActiveDatasetToState();
      renderPreview();
      updateSummary();
    }
    downloadBlob(ds.workbookBlob, ds.fileName, ds.projectName);
  } catch (error) { console.error(error); alert(error.message || '下载失败。'); }
}

// ---------- Compare: helpers ----------
function getProcessedDataStart(rows, powerCol) {
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    if (r && isNumericLike(r[powerCol])) return i;
  }
  return Math.min(1, Math.max(0, rows.length - 1));
}
function processedHeaderLabel(rows, dataStart, col) {
  for (let i = dataStart - 1; i >= 0; i--) {
    const v = rows[i] && rows[i][col];
    if (v !== undefined && v !== null && String(v).trim() !== '') return String(v).trim();
  }
  return indexToColLetter(col);
}
function detectPowerCol(rows, valueCols) {
  if (!valueCols.length) return -1;
  const probe = valueCols[valueCols.length - 1];
  const dataStart = getProcessedDataStart(rows, probe);
  for (const c of valueCols) {
    const label = processedHeaderLabel(rows, dataStart, c);
    if (/pavg|power|功率|\(mw\)/i.test(label)) return c;
  }
  if (valueCols.includes(POWER_COL_DEFAULT)) return POWER_COL_DEFAULT;
  return valueCols[valueCols.length - 1];
}

// ---------- Compare groups ----------
function genCompareGroupId() {
  return `grp_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`;
}
function makeCompareGroup(name) {
  return { id: genCompareGroupId(), name: name || '对比组', snapshots: [], highlightDiff: false };
}
function getCompareGroup(groupId) {
  return state.compareGroups.find((g) => g.id === groupId) || null;
}
function nextCompareGroupName() {
  const names = new Set(state.compareGroups.map((g) => g.name));
  let n = 1;
  while (names.has(`对比组 ${n}`)) n += 1;
  return `对比组 ${n}`;
}
function getDefaultCompareGroup() {
  if (!state.compareGroups.length) state.compareGroups.push(makeCompareGroup('对比组 1'));
  return state.compareGroups[0];
}
function resetCompareGroups() {
  state.compareGroups = [makeCompareGroup('对比组 1')];
  state.crossProjectChannelSelection = {};
  Object.values(state.crossProjectChartInstances || {}).forEach((chart) => { try { chart.destroy(); } catch (e) { /* noop */ } });
  state.crossProjectChartInstances = {};
}
function addCompareGroup() {
  const g = makeCompareGroup(nextCompareGroupName());
  state.compareGroups.push(g);
  renderCompareArea();
  renderDatasetSelectPanel();
  syncPreviewSectionVisibility();
  scrollToEl(els.compareArea, 'nearest');
  return g;
}
function removeCompareGroup(groupId) {
  const idx = state.compareGroups.findIndex((g) => g.id === groupId);
  if (idx < 0) return;
  const g = state.compareGroups[idx];
  if (g.snapshots.length && !confirm(`确定要删除「${g.name}」吗？该组包含 ${g.snapshots.length} 份数据。`)) return;
  state.compareGroups.splice(idx, 1);
  clearCrossProjectChannelSelection(groupId);
  renderCompareArea();
  renderDatasetSelectPanel();
  syncPreviewSectionVisibility();
}
function clearCompareGroup(groupId) {
  const g = getCompareGroup(groupId);
  if (!g || !g.snapshots.length) return;
  if (!confirm(`确定要清空「${g.name}」中的所有数据吗？`)) return;
  g.snapshots = [];
  clearCrossProjectChannelSelection(groupId);
  renderCompareArea();
  renderDatasetSelectPanel();
}
function renameCompareGroup(groupId) {
  const g = getCompareGroup(groupId);
  if (!g) return;
  const name = prompt('重命名对比组：', g.name);
  if (name === null) return;
  const trimmed = name.trim();
  if (!trimmed) return;
  g.name = trimmed;
  renderCompareArea();
  renderDatasetSelectPanel();
}
function findSnapshotById(snapId) {
  for (const g of state.compareGroups) {
    const s = g.snapshots.find((x) => x.id === snapId);
    if (s) return s;
  }
  return null;
}

// ---------- Compare snapshots ----------
function makeSnapshotFromDataset(ds) {
  const colIndices = resolveProcessedColIndices(ds.processedRows);
  const dataRows = ds.processedRows.slice(1);
  const numericMap = computeNumericColumnMap(dataRows, colIndices);
  const numericObj = {};
  colIndices.forEach((ci) => { numericObj[ci] = !!numericMap.get(ci); });
  const projectName = ds.projectName || (state.activeProject ? state.activeProject.name : '未命名项目');
  return {
    id: `snap_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    datasetId: ds.id,
    projectId: ds.projectId || (state.activeProject ? state.activeProject.id : null),
    projectName,
    csvName: ds.fileName || '(未命名 CSV)',
    timestamp: Date.now(),
    colIndices: colIndices.slice(),
    rows: ds.processedRows.map((r) => r.slice()),
    merges: (ds.processedMerges || []).map((m) => ({ ...m })),
    numeric: numericObj,
    csvRows: ds.csvRows,
    csvHeaderRowIndex: ds.csvHeaderRowIndex,
    csvDataStartRow: ds.csvDataStartRow,
    rawCsvMissing: !!ds.rawCsvMissing,
  };
}
function snapshotCurrentProcessed() {
  const ds = getActiveDataset();
  if (!ds || !ds.processedRows || !ds.processedRows.length) { alert('当前数据组还没有结果，请先点击"结果导出"。'); return; }
  const group = getDefaultCompareGroup();
  if (group.snapshots.some((s) => s.datasetId === ds.id)) { alert(`该数据组已在「${group.name}」中。`); scrollToEl(els.compareArea, 'nearest'); return; }
  if (group.snapshots.length >= COMPARE_MAX) { alert(`「${group.name}」最多同时对比 ${COMPARE_MAX} 份，请先移除一份。`); return; }
  group.snapshots.push(makeSnapshotFromDataset(ds));
  renderCompareArea();
  renderDatasetSelectPanel();
  syncPreviewSectionVisibility();
  scrollToEl(els.compareArea, 'nearest');
}
function snapshotAllProcessed() {
  const done = state.datasets.filter((d) => d.processedRows && d.processedRows.length);
  if (!done.length) { alert('没有已生成结果的数据组，请先"结果导出"。'); return; }
  const group = getDefaultCompareGroup();
  let added = 0;
  for (const ds of done) {
    if (group.snapshots.length >= COMPARE_MAX) break;
    if (group.snapshots.some((s) => s.datasetId === ds.id)) continue;
    group.snapshots.push(makeSnapshotFromDataset(ds));
    added += 1;
  }
  renderCompareArea();
  renderDatasetSelectPanel();
  syncPreviewSectionVisibility();
  scrollToEl(els.compareArea, 'nearest');
  if (group.snapshots.length >= COMPARE_MAX && added < done.length) {
    alert(`「${group.name}」最多 ${COMPARE_MAX} 份，已加入 ${group.snapshots.length} 组。`);
  }
}
function removeSnapshot(id) {
  for (const g of state.compareGroups) {
    const before = g.snapshots.length;
    g.snapshots = g.snapshots.filter((s) => s.id !== id);
    if (g.snapshots.length !== before) {
      const sel = state.crossProjectChannelSelection[g.id] || {};
      Object.keys(sel).forEach((key) => { if (sel[key] && sel[key].snapId === id) delete sel[key]; });
      closeCrossProjectChannelChart(g.id);
      break;
    }
  }
  renderCompareArea();
  renderDatasetSelectPanel();
}
function clearAllSnapshots() {
  const group = getDefaultCompareGroup();
  if (!group.snapshots.length) return;
  if (!confirm(`确定要清空「${group.name}」中的所有快照吗？`)) return;
  group.snapshots = [];
  renderCompareArea();
  renderDatasetSelectPanel();
}

function computeCompareDiffMap(snaps, highlightDiff) {
  const result = new Map();
  snaps = snaps || [];
  if (snaps.length < 2 || !highlightDiff) {
    for (const s of snaps) result.set(s.id, new Set());
    return result;
  }
  const baseCols = snaps[0].colIndices;
  const maxRow = Math.max(...snaps.map((s) => s.rows.length));
  for (const s of snaps) result.set(s.id, new Set());
  for (let r = 0; r < maxRow; r++) {
    for (const ci of baseCols) {
      const vals = [];
      let valid = true;
      for (const s of snaps) {
        if (!s.colIndices.includes(ci)) { valid = false; break; }
        const row = s.rows[r];
        if (!row) { valid = false; break; }
        const n = toNumberOrNull(row[ci]);
        if (n === null) { valid = false; break; }
        vals.push(Number(n.toFixed(2)));
      }
      if (!valid) continue;
      const first = vals[0];
      if (vals.some((v) => v !== first)) {
        for (const s of snaps) result.get(s.id).add(`${r}_${ci}`);
      }
    }
  }
  return result;
}

// Click on a highlighted compare cell -> locate the channel in that snapshot's CSV and chart it.
function ensureDatasetForSnapshot(snap) {
  let ds = state.datasets.find((d) => d.id === snap.datasetId);
  if (ds) return ds;
  ds = {
    id: snap.datasetId,
    fileName: snap.csvName,
    csvRows: snap.csvRows,
    csvHeaderRowIndex: snap.csvHeaderRowIndex,
    csvDataStartRow: snap.csvDataStartRow,
    processedRows: snap.rows,
    processedMerges: snap.merges,
    workbookBlob: null,
    projectId: snap.projectId,
    projectName: snap.projectName,
    rawCsvMissing: !!snap.rawCsvMissing,
  };
  state.datasets.push(ds);
  return ds;
}
function handleCompareChartClick(snapId, channel) {
  const snap = findSnapshotById(snapId);
  if (!snap) { alert('对比快照已被移除。'); return; }
  const ds = ensureDatasetForSnapshot(snap);
  locateChannelInCsvAndChart(ds.id, channel);
}

// Find a channel column by metric type (current / voltage / power)
function findChannelColByMetric(rows, hdrIdx, channel, metric) {
  const header = rows[hdrIdx] || [];
  const chLower = String(channel || '').toLowerCase().trim();
  const cand = [];
  for (let c = 0; c < header.length; c++) {
    const h = String(header[c] || '').toLowerCase();
    if (h && h.includes(chLower)) cand.push(c);
  }
  const regex = METRIC_REGEX[metric];
  if (regex) {
    const matched = cand.find((c) => regex.test(String(header[c] || '')));
    if (matched !== undefined) return matched;
  }
  return -1;
}
function compareChannelWaveformsAcrossSnapshots(channel, groupId) {
  const group = (groupId && getCompareGroup(groupId)) || getDefaultCompareGroup();
  const snaps = group ? group.snapshots : [];
  const ch = String(channel || '').trim();
  if (!snaps.length) return;
  if (!ch || ch === '-') { alert('该行没有有效的采样通道编号，无法对比波形。'); return; }

  const activeMetric = state.channelMetricType || METRIC_CURRENT;
  const seriesList = [];
  let refLabels = null;
  let maxLen = 0;
  snaps.forEach((snap, i) => {
    const rows = snap.csvRows;
    if (!rows || !rows.length) return;
    let hdrIdx = snap.csvHeaderRowIndex;
    let dataStart = snap.csvDataStartRow;
    if (hdrIdx < 0) { const d = detectHeaderRow(rows); hdrIdx = d.headerRowIndex; dataStart = d.dataStartRow; }
    const targetC = findChannelColByMetric(rows, hdrIdx, ch, activeMetric);
    if (targetC < 0) return;
    const data = rows.slice(dataStart >= 0 ? dataStart : 1);
    const total = data.length;
    const step = Math.max(1, Math.ceil(total / CHART_MAX_POINTS));
    const ys = [];
    const xs = [];
    for (let r = 0; r < total; r += step) {
      const row = data[r];
      const v = (row[targetC] || '').toString().trim();
      let num = null;
      if (v !== '' && NUMERIC_RE.test(v)) { const n = Number(v); if (Number.isFinite(n)) num = n; }
      ys.push(num);
      xs.push((row[0] || '').toString().trim());
    }
    if (ys.length > maxLen) { maxLen = ys.length; refLabels = xs; }
    const color = DS_COLORS[i % DS_COLORS.length];
    seriesList.push({
      label: `#${i + 1} ${snap.csvName}`,
      data: ys,
      borderColor: color,
      backgroundColor: color + '33',
      pointRadius: 0,
      borderWidth: 1.6,
      tension: 0.15,
      spanGaps: true,
    });
  });
  if (!seriesList.length) { alert(`未能在任一文件中找到采样通道「${ch}」对应的${METRIC_LABELS[activeMetric]}列。`); return; }

  // Reflect context in the CSV preview area.
  const firstSnap = snaps[0];
  const ds = ensureDatasetForSnapshot(firstSnap);
  setActiveDataset(ds.id);
  els.csvColSearch.value = ch;
  performColumnSearch();
  updateSummary();
  renderPreview();

  const yLabel = `${METRIC_LABELS[activeMetric]} (${METRIC_UNITS[activeMetric]})`;
  const type = els.chartType.value || 'line';
  clearChart();
  els.chartContainer.classList.remove('hidden');
  els.chartTitle.textContent = `波形对比：${ch} · ${yLabel}`;
  els.chartMeta.textContent = `叠加 ${seriesList.length} 个文件同一采样通道的${METRIC_LABELS[activeMetric]}波形（X = 时间/第一列，最多绘制 ${CHART_MAX_POINTS} 点/文件）`;
  updateChartMetricSelector();
  const ctx = els.csvChart.getContext('2d');
  state.chartInstance = new Chart(ctx, {
    type,
    data: { labels: refLabels || [], datasets: seriesList },
    options: buildChartOptions(
      {
        title: { display: true, text: `采样通道 ${ch} ${METRIC_LABELS[activeMetric]}波形对比`, font: { size: 12 } },
      },
      {
        scales: {
          x: { title: { display: true, text: '时间 / 第一列', font: { weight: 'bold' } }, ticks: { autoSkip: true, maxTicksLimit: 12, font: { size: 10 } } },
          y: { title: { display: true, text: yLabel, font: { weight: 'bold' } }, ticks: { font: { size: 10 } } },
        },
      }
    ),
  });
  bindChartInteractions(state.chartInstance);
  setTimeout(() => { if (els.chartContainer && !els.chartContainer.classList.contains('hidden')) els.chartContainer.scrollIntoView({ behavior: 'smooth', block: 'center' }); }, 120);
}

function getProjectSelectionKey(snapOrProjectId) {
  if (snapOrProjectId && typeof snapOrProjectId === 'object') return snapOrProjectId.projectId || '__default__';
  return snapOrProjectId || '__default__';
}
function getCrossProjectSelection(groupId) {
  if (!state.crossProjectChannelSelection[groupId]) state.crossProjectChannelSelection[groupId] = {};
  return state.crossProjectChannelSelection[groupId];
}
function clearCrossProjectChannelSelection(groupId) {
  if (groupId && state.crossProjectChannelSelection) delete state.crossProjectChannelSelection[groupId];
  if (groupId && state.crossProjectChartInstances && state.crossProjectChartInstances[groupId]) {
    try { state.crossProjectChartInstances[groupId].destroy(); } catch (e) { /* noop */ }
    delete state.crossProjectChartInstances[groupId];
  }
}
function toggleCrossProjectChannelSelection(groupId, snapId, projectId, channel, colIndex) {
  const group = getCompareGroup(groupId);
  const snap = findSnapshotById(snapId);
  if (!group || !snap) { alert('对比组或快照已被移除。'); return; }
  const key = getProjectSelectionKey(projectId || snap.projectId);
  const sel = getCrossProjectSelection(groupId);
  const ch = String(channel || '').trim();
  if (!ch || ch === '-') return;
  if (sel[key] && sel[key].snapId === snapId && sel[key].channel === ch && Number(sel[key].colIndex) === Number(colIndex)) {
    delete sel[key];
  } else {
    sel[key] = { snapId, channel: ch, colIndex: Number(colIndex) };
  }
  if (state.crossProjectChartInstances[groupId]) {
    try { state.crossProjectChartInstances[groupId].destroy(); } catch (e) { /* noop */ }
    delete state.crossProjectChartInstances[groupId];
  }
  renderCompareArea();
}
function getCrossProjectSeriesFromSelection(groupId) {
  const sel = state.crossProjectChannelSelection[groupId] || {};
  const entries = Object.keys(sel).map((key) => ({ key, item: sel[key], snap: findSnapshotById(sel[key].snapId) })).filter((x) => x.snap);
  const seriesList = [];
  const issues = [];
  let refLabels = [];
  let maxLen = 0;
  const metric = state.crossProjectMetricType[groupId] || METRIC_CURRENT;
  entries.forEach(({ item, snap }, i) => {
    const projectName = snap.projectName || '未指定项目';
    const record = {
      projectName,
      channel: item.channel,
      snapId: item.snapId,
      data: [],
      hasData: false,
      reason: '未找到 CSV 原始数据',
    };
    const rows = snap.csvRows;
    if (!rows || !rows.length) {
      record.reason = 'CSV 原始数据未找到';
    } else {
      let hdrIdx = snap.csvHeaderRowIndex;
      let dataStart = snap.csvDataStartRow;
      if (hdrIdx < 0) {
        const d = detectHeaderRow(rows);
        hdrIdx = d.headerRowIndex;
        dataStart = d.dataStartRow;
      }
      const targetC = findChannelColByMetric(rows, hdrIdx, item.channel, metric);
      if (targetC < 0) {
        record.reason = `${METRIC_LABELS[metric]}列缺失`;
      } else {
        const dataRows = rows.slice(dataStart >= 0 ? dataStart : 1);
        if (!dataRows.length) {
          record.reason = '数据为空';
        } else {
          const step = Math.max(1, Math.ceil(dataRows.length / CHART_MAX_POINTS));
          const xs = [];
          const ys = [];
          let hasNumericPoint = false;
          let hasNonZeroPoint = false;
          for (let r = 0; r < dataRows.length; r += step) {
            const row = dataRows[r] || [];
            const raw = (row[targetC] || '').toString().trim();
            let num = null;
            if (raw !== '' && NUMERIC_RE.test(raw)) {
              const n = Number(raw);
              if (Number.isFinite(n)) {
                num = n;
                hasNumericPoint = true;
                if (n !== 0) hasNonZeroPoint = true;
              }
            }
            xs.push((row[0] || '').toString().trim());
            ys.push(num);
          }
          if (!hasNumericPoint) {
            record.reason = '数据为空';
          } else {
            record.data = ys;
            record.hasData = true;
            if (!hasNonZeroPoint) record.reason = '数据点为 0';
            if (ys.length > maxLen) {
              maxLen = ys.length;
              refLabels = xs;
            }
          }
        }
      }
    }
    const color = record.hasData ? DS_COLORS[i % DS_COLORS.length] : '#B3B3B3';
    if (!record.hasData) issues.push(record);
    seriesList.push({
      label: `${projectName} · ${item.channel}${record.hasData ? '' : '（无原始数据）'}`,
      data: record.hasData ? record.data : [],
      borderColor: color,
      backgroundColor: record.hasData ? color + '33' : 'rgba(179, 179, 179, 0.18)',
      pointRadius: 0,
      borderWidth: 1.7,
      tension: 0.15,
      spanGaps: true,
      borderDash: record.hasData ? [] : [4, 4],
    });
  });
  return { labels: refLabels, datasets: seriesList, issues };
}
function renderCrossProjectChannelBar(group) {
  const snaps = group.snapshots || [];
  const projectMap = new Map();
  snaps.forEach((snap) => {
    const key = getProjectSelectionKey(snap);
    if (!projectMap.has(key)) projectMap.set(key, snap.projectName || (key === '__default__' ? '未指定项目' : key));
  });
  const sel = state.crossProjectChannelSelection[group.id] || {};
  const selectedCount = Array.from(projectMap.keys()).filter((key) => sel[key]).length;
  const projectCount = projectMap.size;
  const disabled = projectCount < 2 || selectedCount < projectCount;
  const chips = Array.from(projectMap.entries()).map(([key, name]) => {
    const item = sel[key];
    const text = item ? `${name}：${item.channel}（点击表格切换）` : `${name}：未选择`;
    return `<span class="cp-sel-chip ${item ? 'active' : ''}" title="${escapeHtml(text)}">${escapeHtml(text)}</span>`;
  }).join('');
  const tip = projectCount < 2 ? '跨项目通道对比需要至少 2 个项目' : '每个项目各选 1 个通道后可生成对比曲线';
  return `<div class="cp-channel-bar" data-group-id="${escapeHtml(group.id)}"><div class="cp-channel-title"><span class="material-symbols-outlined" style="font-size:15px;vertical-align:-3px">show_chart</span> 通道对比</div><div class="cp-sel-list">${chips}</div><button type="button" class="cmp-commoncol-btn cmp-commoncol-btn-apply" data-action="cross-generate" data-group-id="${escapeHtml(group.id)}" ${disabled ? 'disabled' : ''}>生成对比曲线</button><button type="button" class="cmp-commoncol-btn" data-action="cross-clear" data-group-id="${escapeHtml(group.id)}">清空选择</button><button type="button" class="cmp-commoncol-btn" data-action="cross-close" data-group-id="${escapeHtml(group.id)}">关闭图表</button><span class="cmp-commoncol-state">${escapeHtml(tip)}</span></div>`;
}
function renderCrossProjectChartShell(groupId) {
  const activeMetric = state.crossProjectMetricType[groupId] || METRIC_CURRENT;
  const metricBtns = [METRIC_CURRENT, METRIC_VOLTAGE, METRIC_POWER].map((m) => {
    const label = METRIC_LABELS[m];
    const cls = m === activeMetric ? 'chart-metric-btn active' : 'chart-metric-btn';
    return `<button type="button" class="${cls}" data-cross-metric="${m}" data-group-id="${escapeHtml(groupId)}">${escapeHtml(label)}</button>`;
  }).join('');
  const metricSelector = `<div class="chart-metric-selector" style="margin-left:12px"><span class="chart-metric-label">指标：</span>${metricBtns}</div>`;
  const unit = METRIC_UNITS[activeMetric] || 'mW';
  const metricLabel = METRIC_LABELS[activeMetric] || '功率 (P)';
  return `<div class="cp-chart-panel hidden" data-cross-chart-panel="${escapeHtml(groupId)}"><div class="cp-chart-head"><div><div class="cp-chart-title">跨项目通道波形对比${metricSelector}</div><div class="cp-chart-meta">X = 时间/第一列，最多绘制 ${CHART_MAX_POINTS} 点/文件；Y = ${metricLabel} (${unit})</div></div></div><div class="cp-chart-warning hidden" data-cross-chart-warning="${escapeHtml(groupId)}"></div><div class="cp-chart-canvas-wrap"><canvas data-cross-chart-canvas="${escapeHtml(groupId)}"></canvas></div></div>`;
}
function updateCrossProjectChartWarning(panel, groupId, issues) {
  if (!panel) return;
  const warningEl = panel.querySelector(`[data-cross-chart-warning="${CSS.escape(groupId)}"]`);
  if (!warningEl) return;
  if (!issues || !issues.length) {
    warningEl.classList.add('hidden');
    warningEl.innerHTML = '';
    return;
  }
  const items = issues.map((issue) => `<li>${escapeHtml(`${issue.projectName} · ${issue.channel}：${issue.reason || '未找到 CSV 原始数据'}`)}</li>`).join('');
  warningEl.innerHTML = `<div class="cp-chart-warning-title">⚠️ 以下项目通道未找到 CSV 原始数据或暂无法绘制曲线：</div><ul>${items}</ul>`;
  warningEl.classList.remove('hidden');
}
function generateCrossProjectChannelChart(groupId) {
  const group = getCompareGroup(groupId);
  if (!group) return;
  const projectKeys = new Set((group.snapshots || []).map((s) => getProjectSelectionKey(s)));
  const sel = state.crossProjectChannelSelection[groupId] || {};
  const selectedCount = Array.from(projectKeys).filter((key) => sel[key]).length;
  if (projectKeys.size < 2 || selectedCount < projectKeys.size) { alert('请先为每个项目各选择一个通道。'); return; }
  const data = getCrossProjectSeriesFromSelection(groupId);
  if (!data.datasets.length) { alert('请先为每个项目各选择一个通道。'); return; }
  const panel = els.compareGroupsContainer.querySelector(`[data-cross-chart-panel="${CSS.escape(groupId)}"]`);
  const canvas = els.compareGroupsContainer.querySelector(`[data-cross-chart-canvas="${CSS.escape(groupId)}"]`);
  if (!panel || !canvas) return;
  if (state.crossProjectChartInstances[groupId]) { try { state.crossProjectChartInstances[groupId].destroy(); } catch (e) { /* noop */ } }
  panel.classList.remove('hidden');
  updateCrossProjectChartWarning(panel, groupId, data.issues || []);
  const chartData = { labels: data.labels, datasets: data.datasets };
  const hasDrawableData = data.datasets.some((ds) => Array.isArray(ds.data) && ds.data.some((value) => Number.isFinite(value)));
  const activeMetric = state.crossProjectMetricType[groupId] || METRIC_CURRENT;
  const yAxisLabel = `${METRIC_LABELS[activeMetric]} (${METRIC_UNITS[activeMetric]})`;
  const chartExtraOptions = hasDrawableData ? { scales: { x: { title: { display: true, text: '时间 / 第一列', font: { weight: 'bold' } }, ticks: { autoSkip: true, maxTicksLimit: 12, font: { size: 10 } } }, y: { title: { display: true, text: yAxisLabel, font: { weight: 'bold' } }, ticks: { font: { size: 10 } } } } } : { scales: { x: { title: { display: true, text: '时间 / 第一列', font: { weight: 'bold' } }, ticks: { autoSkip: true, maxTicksLimit: 12, font: { size: 10 } } }, y: { title: { display: true, text: yAxisLabel, font: { weight: 'bold' } }, ticks: { font: { size: 10 } }, suggestedMin: 0, suggestedMax: 1 } } };
  state.crossProjectChartInstances[groupId] = new Chart(canvas.getContext('2d'), {
    type: 'line',
    data: chartData,
    options: buildChartOptions({ title: { display: true, text: `跨项目通道波形对比 · ${METRIC_LABELS[activeMetric]}`, font: { size: 12 } } }, chartExtraOptions),
  });
  bindChartInteractions(state.crossProjectChartInstances[groupId]);
  // Update metric buttons active state in the panel
  panel.querySelectorAll('.chart-metric-btn[data-cross-metric]').forEach((btn) => {
    btn.classList.toggle('active', btn.dataset.crossMetric === activeMetric);
  });
  panel.scrollIntoView({ behavior: 'smooth', block: 'center' });
}
function closeCrossProjectChannelChart(groupId) {
  if (state.crossProjectChartInstances[groupId]) { try { state.crossProjectChartInstances[groupId].destroy(); } catch (e) { /* noop */ } delete state.crossProjectChartInstances[groupId]; }
  const panel = els.compareGroupsContainer.querySelector(`[data-cross-chart-panel="${CSS.escape(groupId)}"]`);
  if (panel) panel.classList.add('hidden');
}

function renderSnapshotTable(snap, diffSet) {
  const rows = snap.rows;
  if (!rows.length) return '<div class="p-3 text-xs text-slate-500">无数据</div>';
  const colIndices = snap.colIndices;
  const numeric = snap.numeric || {};

  const valueCols = colIndices.filter((c) => c >= COMPARE_COMMON_END);
  const powerCol = valueCols.length ? detectPowerCol(rows, valueCols) : -1;
  let maxRow = -1;
  let maxVal = -Infinity;
  if (powerCol >= 0) {
    const dstart = getProcessedDataStart(rows, powerCol);
    for (let r = dstart; r < rows.length; r += 1) {
      const v = toNumberOrNull(rows[r] && rows[r][powerCol]);
      if (v !== null && v > maxVal) {
        maxVal = v;
        maxRow = r;
      }
    }
  }
  const snapChannelCol = detectChannelCol(rows);
  const channelAtMax = maxRow >= 0 && rows[maxRow]
    ? (rows[maxRow][snapChannelCol] === null || rows[maxRow][snapChannelCol] === undefined ? '' : String(rows[maxRow][snapChannelCol]))
    : '';

  const numericMap = new Map();
  colIndices.forEach((ci) => numericMap.set(ci, !!numeric[ci]));
  const mergeMeta = buildDisplayMergeMeta(snap.merges || [], colIndices, rows.length);
  const headerRowCount = Math.max(1, powerCol >= 0 ? getProcessedDataStart(rows, powerCol) : 1);

  const table = document.createElement('table');
  table.className = 'resizable-table compact-table numeric-uniform';
  const thead = document.createElement('thead');
  const tbody = document.createElement('tbody');
  table.appendChild(thead);
  table.appendChild(tbody);

  appendProcessedSectionRows(thead, rows, 0, headerRowCount, colIndices, numericMap, mergeMeta, { header: true, tableType: 'snapshot', valueColSet: detectValueColumns(rows, colIndices), channelCol: detectChannelCol(rows) });
  appendProcessedSectionRows(tbody, rows, headerRowCount, rows.length, colIndices, numericMap, mergeMeta, {
    tableType: 'snapshot',
    snapId: snap.id,
    diffSet,
    powerCol,
    channelAtMax,
    maxRow,
    valueColSet: detectValueColumns(rows, colIndices),
    channelCol: detectChannelCol(rows),
  });

  return table.outerHTML;
}

// Resolve which common columns (index < COMPARE_COMMON_END) to show in compare
// tables. Default (state.compareCommonColIndices === null) shows only the
// sampling-channel (QEPM) column.
function resolveCompareCommonCols(cmpChannelCol, maxColsRef) {
  const sel = state.compareCommonColIndices;
  let cols;
  if (!sel) {
    cols = (cmpChannelCol >= 0 && cmpChannelCol < maxColsRef) ? [cmpChannelCol] : [];
  } else {
    cols = sel.filter((c) => c >= 0 && c < maxColsRef && c < COMPARE_COMMON_END);
  }
  if (!cols.length) {
    if (cmpChannelCol >= 0 && cmpChannelCol < maxColsRef) cols = [cmpChannelCol];
    else if (maxColsRef > 0) cols = [0];
  }
  return [...new Set(cols)].sort((a, b) => a - b);
}

function resolveCompareCommonColsForSnap(snap) {
  const availableCommonCols = (snap.colIndices || []).filter((c) => c >= 0 && c < COMPARE_COMMON_END);
  if (!availableCommonCols.length) return [];
  const availableSet = new Set(availableCommonCols);
  const rows = snap.rows || [];
  const channelCol = detectChannelCol(rows);
  const vavgCol = detectVavgCol(rows);

  // Normalise project key (empty -> "__default__") for per-project overrides.
  const projectId = snap.projectId || '__default__';
  const perProjectMap = state.compareCommonColIndicesByProject || {};
  const hasProjectKey = Object.prototype.hasOwnProperty.call(perProjectMap, projectId);
  const projectSetting = hasProjectKey ? perProjectMap[projectId] : undefined;

  let cols;
  if (Array.isArray(projectSetting) && projectSetting.length) {
    // 1) Per-project explicit common-column selection.
    cols = projectSetting.filter((c) => availableSet.has(c));
  } else if (Array.isArray(state.compareCommonColIndices) && state.compareCommonColIndices.length) {
    // 2) Global common-column selection used as fallback when no per-project override.
    cols = state.compareCommonColIndices.filter((c) => availableSet.has(c));
  } else {
    // 3) Default columns: QEPM channel + Vavg (if present).
    cols = [];
    if (channelCol >= 0 && availableSet.has(channelCol)) cols.push(channelCol);
    if (vavgCol >= 0 && availableSet.has(vavgCol) && vavgCol !== channelCol) cols.push(vavgCol);
  }

  if (!cols.length) {
    // Still nothing after filtering (e.g. channel/Vavg missing in this snapshot) —
    // fall back to at least one common header so the table remains usable.
    if (channelCol >= 0 && availableSet.has(channelCol)) cols.push(channelCol);
    else cols.push(availableCommonCols[0]);
  }

  return [...new Set(cols)].sort((a, b) => a - b);
}

// Lightweight control bar (rendered atop the compare groups) that lets users
// customise which common columns appear in every same-project / cross-project
// compare view.
function renderCompareCommonColBar() {
  const sel = state.compareCommonColIndices;
  const val = sel ? sel.map((c) => indexToColLetter(c)).join(',') : '';
  const stateText = sel
    ? `当前：全局自定义公共列 ${escapeHtml(val)}（未针对某个项目单独设置时生效）`
    : '当前：默认显示「采样通道编号（QEPM）」+「Vavg」列（未针对某个项目单独设置时生效，同项目 / 跨项目对比均生效）';
  const placeholder = '留空 = 使用默认「采样通道编号（QEPM）」+「Vavg」列，可填如 A-D,M 作为全局默认；仅对未按项目单独设置的对比生效';
  return `
    <div class="cmp-commoncol-bar">
      <span class="cmp-commoncol-label"><span class="material-symbols-outlined" style="font-size:15px;vertical-align:-3px">view_column</span> 对比公共列（全局默认）：</span>
      <input id="cmpCommonColRange" type="text" class="cmp-commoncol-input" placeholder="${escapeHtml(placeholder)}" value="${escapeHtml(val)}" />
      <button type="button" class="cmp-commoncol-btn cmp-commoncol-btn-apply" data-action="cmp-common-apply">应用</button>
      <button type="button" class="cmp-commoncol-btn" data-action="cmp-common-default">仅默认列</button>
      <button type="button" class="cmp-commoncol-btn" data-action="cmp-common-all">全部公共列</button>
      <span class="cmp-commoncol-state">${stateText}</span>
    </div>`;
}

// Apply the expression typed in #cmpCommonColRange to the global common-column
// selection. Empty / invalid input falls back to default (QEPM + Vavg).
function applyCompareCommonColExpr() {
  const input = document.getElementById('cmpCommonColRange');
  if (!input) return;
  const expr = (input.value || '').trim();
  if (!expr) { state.compareCommonColIndices = null; renderCompareArea(); return; }
  const parsed = parseColRange(expr);
  const filtered = (parsed || []).filter((c) => c >= 0 && c < COMPARE_COMMON_END);
  state.compareCommonColIndices = filtered.length ? filtered : null;
  renderCompareArea();
}

function getProjectKey(projectId) {
  return projectId || '__default__';
}

function getProjectAvailableCommonCols(projectId) {
  const key = getProjectKey(projectId);
  const colsSet = new Set();
  for (const g of state.compareGroups) {
    for (const snap of g.snapshots || []) {
      if (!snap) continue;
      const snapKey = getProjectKey(snap.projectId);
      if (snapKey !== key) continue;
      (snap.colIndices || []).forEach((ci) => {
        if (ci >= 0 && ci < COMPARE_COMMON_END) colsSet.add(ci);
      });
    }
  }
  const cols = Array.from(colsSet).sort((a, b) => a - b);
  // If we couldn't infer any project-specific common cols, fall back to the
  // generic "all common" range [0, COMPARE_COMMON_END).
  return cols.length ? cols : Array.from({ length: COMPARE_COMMON_END }, (_, i) => i);
}

function getProjectCurrentCommonCols(projectId) {
  const key = getProjectKey(projectId);
  const perProjectMap = state.compareCommonColIndicesByProject || {};
  const hasProjectKey = Object.prototype.hasOwnProperty.call(perProjectMap, key);
  const projectSetting = hasProjectKey ? perProjectMap[key] : undefined;
  if (Array.isArray(projectSetting) && projectSetting.length) {
    return projectSetting.slice();
  }
  if (Array.isArray(state.compareCommonColIndices) && state.compareCommonColIndices.length) {
    return state.compareCommonColIndices.slice();
  }
  return null;
}

function renderProjectCommonColBars(snaps) {
  const projectMap = new Map(); // key -> { name }
  (snaps || []).forEach((snap) => {
    if (!snap) return;
    const key = getProjectKey(snap.projectId);
    if (!projectMap.has(key)) {
      const name = snap.projectName || (key === '__default__' ? '未指定项目' : key);
      projectMap.set(key, { name });
    }
  });
  if (!projectMap.size) return '';
  const placeholder = '留空 = 使用默认「采样通道编号（QEPM）」+「Vavg」列，或继承全局设置；仅影响当前项目的对比视图';
  const parts = [];
  projectMap.forEach(({ name }, key) => {
    const current = getProjectCurrentCommonCols(key);
    const val = Array.isArray(current) ? current.map((c) => indexToColLetter(c)).join(',') : '';
    parts.push(`
      <div class="cmp-commoncol-bar" data-project-common-bar="1" data-project-id="${escapeHtml(key)}">
        <span class="cmp-commoncol-label"><span class="material-symbols-outlined" style="font-size:15px;vertical-align:-3px">view_column</span> 项目：${escapeHtml(name)}</span>
        <input type="text" class="cmp-commoncol-input" data-role="cmp-project-input" data-project-id="${escapeHtml(key)}" placeholder="${escapeHtml(placeholder)}" value="${escapeHtml(val)}" />
        <button type="button" class="cmp-commoncol-btn cmp-commoncol-btn-apply" data-action="cmp-project-apply" data-project-id="${escapeHtml(key)}">应用</button>
        <button type="button" class="cmp-commoncol-btn" data-action="cmp-project-default" data-project-id="${escapeHtml(key)}">仅默认列</button>
        <button type="button" class="cmp-commoncol-btn" data-action="cmp-project-all" data-project-id="${escapeHtml(key)}">全部公共列</button>
        <button type="button" class="cmp-commoncol-btn" data-action="cmp-project-reset-global" data-project-id="${escapeHtml(key)}">重置为全局默认</button>
      </div>`);
  });
  return parts.join('');
}

function applyProjectCommonColExpr(projectId) {
  const key = getProjectKey(projectId);
  if (!key || !els.compareGroupsContainer) return;
  const inputs = els.compareGroupsContainer.querySelectorAll('input[data-role="cmp-project-input"]');
  let input = null;
  inputs.forEach((el) => {
    if (el.dataset.projectId === key) input = el;
  });
  const expr = input ? (input.value || '').trim() : '';
  const parsed = expr ? parseColRange(expr) : null;
  const filtered = (parsed || []).filter((c) => c >= 0 && c < COMPARE_COMMON_END);
  // Empty expression or invalid input falls back to per-project default (null).
  state.compareCommonColIndicesByProject[key] = filtered.length ? filtered : null;
  renderCompareArea();
}

function renderSameProjectCompare(snaps) {
  const ref = snaps[0];
  const cmpChannelCol = detectChannelCol(ref.rows);
  const maxColsRef = getColCount(ref.rows.map((r) => r.map((v) => (v === null || v === undefined ? '' : v))));
  const commonCols = resolveCompareCommonColsForSnap(ref);
  let valueCols = COMPARE_VALUE_COLS.filter((c) => c < maxColsRef);
  if (!valueCols.length) valueCols = ref.colIndices.filter((c) => c >= COMPARE_COMMON_END);
  const powerCol = detectPowerCol(ref.rows, valueCols);
  const dataStart = getProcessedDataStart(ref.rows, powerCol >= 0 ? powerCol : valueCols[valueCols.length - 1]);
  const maxRows = Math.max(...snaps.map((s) => s.rows.length));

  let gSpread = -Infinity;
  let gSpreadRow = -1;
  for (let r = dataStart; r < maxRows; r += 1) {
    let mn = Infinity;
    let mx = -Infinity;
    let cnt = 0;
    for (const s of snaps) {
      const v = toNumberOrNull(s.rows[r] && s.rows[r][powerCol]);
      if (v === null) continue;
      cnt += 1;
      if (v < mn) mn = v;
      if (v > mx) mx = v;
    }
    if (cnt >= 2) {
      const spread = mx - mn;
      if (spread > gSpread) {
        gSpread = spread;
        gSpreadRow = r;
      }
    }
  }

  const commonLabels = commonCols.map((c) => ({ letter: indexToColLetter(c), idx: c, name: processedHeaderLabel(ref.rows, dataStart, c) }));
  const valueLabels = valueCols.map((c) => ({ letter: indexToColLetter(c), idx: c, name: processedHeaderLabel(ref.rows, dataStart, c), isPower: c === powerCol }));
  const mergeMeta = buildDisplayMergeMeta(ref.merges || [], commonCols, ref.rows.length);

  let html = '<div class="cmp-legend">';
  snaps.forEach((s, i) => {
    const color = DS_COLORS[i % DS_COLORS.length];
    html += `<div class="cmp-legend-item"><span class="cmp-legend-swatch" style="background:${color}"></span><span class="cmp-legend-name" title="${escapeHtml(s.csvName)}">#${i + 1} ${escapeHtml(s.csvName)}</span><button class="cmp-legend-x" data-action="remove-snap" data-id="${s.id}" title="移除此份"><span class="material-symbols-outlined" style="font-size:14px">close</span></button></div>`;
  });
  html += '</div>';

  const table = document.createElement('table');
  table.className = 'cmp-aligned compact-table numeric-uniform resizable-table';
  const thead = document.createElement('thead');
  const tbody = document.createElement('tbody');
  table.appendChild(thead);
  table.appendChild(tbody);

  const headerTr1 = document.createElement('tr');
  commonLabels.forEach((cl) => {
    const th = document.createElement('th');
    th.rowSpan = 2;
    th.className = 'cmp-common-th';
    th.dataset.resizeCol = `common_${cl.idx}`;
    th.innerHTML = `<div class="th-letter" style="font-size:9px">${cl.letter}</div><span class="th-truncate" style="max-width:80px" data-full="${escapeHtml(cl.name)}" data-letter="${cl.letter}" data-idx="${cl.idx + 1}">${escapeHtml(cl.name || '—')}</span>`;
    headerTr1.appendChild(th);
  });
  snaps.forEach((s, i) => {
    const color = DS_COLORS[i % DS_COLORS.length];
    const th = document.createElement('th');
    th.colSpan = valueCols.length;
    th.className = 'cmp-ds-th';
    th.style.borderBottom = `3px solid ${color}`;
    th.innerHTML = `<span class="cmp-ds-badge" style="background:${color}">#${i + 1}</span> <span class="cmp-ds-name" title="${escapeHtml(s.csvName)}">${escapeHtml(s.csvName)}</span>`;
    headerTr1.appendChild(th);
  });
  thead.appendChild(headerTr1);

  const headerTr2 = document.createElement('tr');
  snaps.forEach(() => {
    valueLabels.forEach((vl) => {
      const th = document.createElement('th');
      th.dataset.resizeCol = `value_${vl.idx}`;
      if (vl.isPower) th.classList.add('cmp-power-th');
      th.innerHTML = `<div class="th-letter" style="font-size:9px">${vl.letter}</div><span class="th-truncate" style="max-width:66px" data-full="${escapeHtml(vl.name)}" data-letter="${vl.letter}" data-idx="${vl.idx + 1}">${escapeHtml(vl.name || '—')}</span>`;
      headerTr2.appendChild(th);
    });
  });
  thead.appendChild(headerTr2);

  for (let r = dataStart; r < maxRows; r += 1) {
    const pVals = snaps.map((s) => toNumberOrNull(s.rows[r] && s.rows[r][powerCol]));
    const present = pVals.filter((v) => v !== null);
    const distinct = new Set(present.map((v) => formatNumeric2(v)));
    const isDiff = present.length >= 2 && distinct.size > 1;
    let pMax = -Infinity;
    let pMin = Infinity;
    present.forEach((v) => {
      if (v > pMax) pMax = v;
      if (v < pMin) pMin = v;
    });
    const channelVal = ref.rows[r] ? (ref.rows[r][cmpChannelCol] === null || ref.rows[r][cmpChannelCol] === undefined ? '' : String(ref.rows[r][cmpChannelCol])) : '';
    const canClick = channelVal && channelVal !== '-';

    const tr = document.createElement('tr');
    commonCols.forEach((c) => {
      const td = document.createElement('td');
      td.className = 'cmp-common-td';
      td.dataset.resizeCol = `common_${c}`;
      const val = ref.rows[r] ? (ref.rows[r][c] === null || ref.rows[r][c] === undefined ? '' : ref.rows[r][c]) : '';
      const displayText = formatNumeric2(val);
      if (c === cmpChannelCol && canClick) {
        td.classList.add('clickable-power');
        if (isDiff) td.classList.add('channel-highlight');
        td.dataset.action = 'chart-overlay';
        td.dataset.channel = channelVal;
        td.title = `点击：对比各文件通道「${channelVal}」的功率波形差异`;
      } else {
        td.title = displayText;
      }
      td.textContent = displayText;
      tr.appendChild(td);
    });

    snaps.forEach((s, si) => {
      valueCols.forEach((c) => {
        const td = document.createElement('td');
        td.dataset.resizeCol = `value_${c}`;
        td.classList.add('numeric-col', 'value-col-full');
        const val = s.rows[r] ? (s.rows[r][c] === null || s.rows[r][c] === undefined ? '' : s.rows[r][c]) : '';
        if (c === powerCol) {
          if (canClick) {
            td.classList.add('clickable-power');
            td.dataset.action = 'chart-overlay';
            td.dataset.channel = channelVal;
            td.title = '点击：对比各文件该通道的功率波形差异';
          }
          if (isDiff) {
            td.classList.add('compare-diff-power');
            const vNum = pVals[si];
            if (vNum !== null && vNum === pMax) td.classList.add('compare-diff-hi');
            else if (vNum !== null && vNum === pMin) td.classList.add('compare-diff-lo');
            if (r === gSpreadRow) td.classList.add('compare-max-diff');
          }
        }
        const displayText = formatNumeric2(val);
        td.textContent = displayText;
        if (!td.title) td.title = displayText;
        tr.appendChild(td);
      });
    });
    tbody.appendChild(tr);
  }

  html += `<div class="cmp-aligned-scroll tight-scroll">${table.outerHTML}</div>`;
  const powerLetter = powerCol >= 0 ? indexToColLetter(powerCol) : 'P';
  html += `<p class="cmp-hint"><span class="material-symbols-outlined" style="font-size:14px;vertical-align:-2px">tips_and_updates</span> 同项目对比：左侧公共列<b>默认展示「采样通道编号（QEPM）」+「Vavg」两列</b>，可在上方「对比公共列」全局控件或按项目控件条中自定义要展示的公共列（如 <code>A-D,M</code>，逐列独立展示、支持拖动表头边缘调节列宽）；右侧按文件 #1/#2/#3… 并排展示 N/O/P。系统逐行对比各文件 <b>Power（${powerLetter} 列 Pavg(mW)）</b> 的差异：数值不一致的行会<span class="cmp-hint-hl">高亮</span>（最大值<span class="cmp-hint-hi">偏红</span>、最小值<span class="cmp-hint-lo">偏蓝</span>），差异最大的一行以<span class="cmp-hint-max">加粗描边</span>标注。<b>点击 M 采样通道或任意 P 单元格</b>，即可在下方按同一采样通道叠加各文件的功率波形，直观对比波形差异。</p>`;
  return html;
}

function renderCrossProjectSnapshotTable(snap, diffSet, groupId) {
  const rows = snap.rows || [];
  if (!rows.length) return '<div class="p-3 text-xs text-slate-500">无数据</div>';

  const colIndices = snap.colIndices || [];
  const numeric = snap.numeric || {};
  const commonCols = resolveCompareCommonColsForSnap(snap);
  let valueCols = COMPARE_VALUE_COLS.filter((c) => colIndices.includes(c));
  if (!valueCols.length) valueCols = colIndices.filter((c) => c >= COMPARE_COMMON_END);
  const displayCols = [...commonCols, ...valueCols];
  if (!displayCols.length) return '<div class="p-3 text-xs text-slate-500">无可展示列</div>';

  const powerCol = valueCols.length ? detectPowerCol(rows, valueCols) : -1;
  const channelCol = detectChannelCol(rows);
  const headerRefCol = powerCol >= 0 ? powerCol : (valueCols[0] ?? displayCols[0]);
  const dataStart = getProcessedDataStart(rows, headerRefCol);

  const numericMap = new Map();
  displayCols.forEach((ci) => numericMap.set(ci, !!numeric[ci]));
  const valueColSet = new Set(valueCols);

  const table = document.createElement('table');
  table.className = 'resizable-table compact-table numeric-uniform';
  const thead = document.createElement('thead');
  const tbody = document.createElement('tbody');
  table.appendChild(thead);
  table.appendChild(tbody);

  const headerTr = document.createElement('tr');
  displayCols.forEach((ci) => {
    const th = document.createElement('th');
    const isCommon = ci < COMPARE_COMMON_END;
    th.dataset.resizeCol = isCommon ? `xcommon_${snap.id}_${ci}` : `xvalue_${snap.id}_${ci}`;
    if (numericMap.get(ci)) th.classList.add('numeric-col');
    if (valueColSet.has(ci)) th.classList.add('value-col-full');
    const label = processedHeaderLabel(rows, dataStart, ci);
    th.innerHTML = `<div class="th-letter" style="font-size:9px">${indexToColLetter(ci)}</div><span class="th-truncate" style="max-width:${isCommon ? '92px' : '72px'}" data-full="${escapeHtml(label)}" data-letter="${indexToColLetter(ci)}" data-idx="${ci + 1}">${escapeHtml(label || '—')}</span>`;
    headerTr.appendChild(th);
  });
  thead.appendChild(headerTr);

  for (let r = dataStart; r < rows.length; r += 1) {
    const row = rows[r] || [];
    const tr = document.createElement('tr');
    displayCols.forEach((ci) => {
      const td = document.createElement('td');
      const isCommon = ci < COMPARE_COMMON_END;
      td.dataset.resizeCol = isCommon ? `xcommon_${snap.id}_${ci}` : `xvalue_${snap.id}_${ci}`;
      if (numericMap.get(ci)) td.classList.add('numeric-col');
      if (valueColSet.has(ci)) td.classList.add('value-col-full');
      const val = ci < row.length ? normalizeCellValue(row[ci]) : '';
      const displayText = formatNumeric2(val);
      td.textContent = displayText;
      td.title = displayText;
      if (diffSet && diffSet.has(`${r}_${ci}`)) td.classList.add('compare-diff');
      if (ci === powerCol) td.classList.add('compare-diff-power');

      const channelText = String(channelCol >= 0 && row[channelCol] !== null && row[channelCol] !== undefined ? row[channelCol] : '').trim();
      const projectKey = getProjectSelectionKey(snap);
      const selected = state.crossProjectChannelSelection[groupId] && state.crossProjectChannelSelection[groupId][projectKey];
      const isSelectedRow = selected && selected.snapId === snap.id && selected.channel === channelText;
      if (isSelectedRow) tr.classList.add('cp-selected-row');
      if ((ci === channelCol || ci === powerCol) && channelText && channelText !== '-') {
        td.classList.add('clickable-power');
        if (isSelectedRow) td.classList.add('cp-selected');
        td.dataset.action = 'cross-select';
        td.dataset.channel = channelText;
        td.dataset.groupId = groupId;
        td.dataset.snapId = snap.id;
        td.dataset.projectId = projectKey;
        td.dataset.colIndex = channelCol;
        td.title = isSelectedRow ? '已选择；再次点击取消本项目通道选择' : '点击：选择本项目该通道用于跨项目功率曲线对比';
      }
      tr.appendChild(td);
    });
    tbody.appendChild(tr);
  }

  return table.outerHTML;
}

function renderCompareArea() {
  const container = els.compareGroupsContainer;
  if (!container) return;
  const processedCount = state.datasets.filter((d) => d.processedRows && d.processedRows.length).length;
  const anySnap = state.compareGroups.some((g) => g.snapshots.length > 0);
  if (!processedCount && !anySnap) {
    els.compareArea.classList.add('hidden');
    container.innerHTML = '';
    if (els.compareGroupsChip) els.compareGroupsChip.textContent = '';
    return;
  }
  els.compareArea.classList.remove('hidden');
  if (els.compareGroupsChip) {
    const totalSnaps = state.compareGroups.reduce((sum, g) => sum + g.snapshots.length, 0);
    els.compareGroupsChip.textContent = `${state.compareGroups.length} 个对比组 · 共 ${totalSnaps} 份`;
  }
  if (!state.compareGroups.length) {
    container.innerHTML = '<div class="cmp-empty-groups">还没有对比组，点击右上角「➕ 新建对比组」创建。</div>';
    return;
  }
  const bar = anySnap ? renderCompareCommonColBar() : '';
  container.innerHTML = bar + state.compareGroups.map((g, gi) => renderCompareGroupBlock(g, gi)).join('');
  initResizableTables(container);
  applyStickyColumns(container);
}

function renderCompareGroupBlock(group, gIndex) {
  const snaps = group.snapshots;
  const count = snaps.length;
  const sameProject = count >= 1 && snaps.every((s) => s.projectId && s.projectId === snaps[0].projectId);
  let modeText;
  let modeCls;
  if (count === 0) { modeText = '空组'; modeCls = 'cmp-mode-wait'; }
  else if (count === 1) { modeText = '单组数据预览'; modeCls = 'cmp-mode-same'; }
  else if (sameProject) { modeText = '同项目对比 · 对齐 N/O/P'; modeCls = 'cmp-mode-same'; }
  else { modeText = '跨项目对比 · 并排'; modeCls = 'cmp-mode-diff'; }
  const gid = escapeHtml(group.id);
  return `
    <div class="cmp-group" data-group-id="${gid}">
      <div class="cmp-group-head">
        <div class="cmp-group-head-left">
          <span class="cmp-group-badge">#${gIndex + 1}</span>
          <span class="cmp-group-title" data-action="rename-group" data-group-id="${gid}" title="点击重命名">${escapeHtml(group.name)}</span>
          <span class="cmp-group-count">${count} / ${COMPARE_MAX}</span>
          <span class="cmp-mode-chip ${modeCls}">${modeText}</span>
        </div>
        <div class="cmp-group-head-right">
          <label class="cmp-group-hl"><input type="checkbox" data-action="group-highlight" data-group-id="${gid}" ${group.highlightDiff ? 'checked' : ''}/> 高亮差异</label>
          <button type="button" class="template-btn template-btn-sm" data-action="group-clear" data-group-id="${gid}">清空本组</button>
          <button type="button" class="cmp-group-remove-btn" data-action="group-remove" data-group-id="${gid}" title="删除整个对比组">
            <span class="material-symbols-outlined" style="font-size:14px;vertical-align:-2px">delete</span> 删除本组
          </button>
        </div>
      </div>
      <div class="cmp-group-body">${renderCompareGroupBody(group)}</div>
    </div>`;
}

function renderCompareGroupBody(group) {
  const snaps = group.snapshots;
  const count = snaps.length;
  const gid = escapeHtml(group.id);
  if (!count) {
    return `<div class="cmp-group-empty">本组暂无数据。在上方「数据组选择」面板里点击「${escapeHtml(group.name)}」标签，把数据集加入本组。</div>`;
  }
  const sameProject = snaps.every((s) => s.projectId && s.projectId === snaps[0].projectId);
  if (sameProject) {
    return `<div class="cmp-aligned-wrap" data-group-id="${gid}">${renderSameProjectCompare(snaps)}</div>`;
  }
  const diffMap = computeCompareDiffMap(snaps, group.highlightDiff);
  const projectBars = renderProjectCommonColBars(snaps);
  const cards = snaps.map((snap, idx) => `
    <div class="compare-card" data-id="${snap.id}">
      <div class="compare-card-head">
        <div class="min-w-0">
          <div class="compare-card-title" title="${escapeHtml(snap.projectName)}">#${idx + 1} ${escapeHtml(snap.projectName)}</div>
          <div class="compare-card-meta" title="${escapeHtml(snap.csvName)}">CSV：${escapeHtml(snap.csvName)} · ${formatTime(snap.timestamp)}</div>
        </div>
        <button class="template-btn template-btn-danger template-btn-sm" data-action="remove-snap" data-id="${snap.id}" title="移除此份对比">
          <span class="material-symbols-outlined text-sm">close</span>
        </button>
      </div>
      <div class="table-wrap tight-scroll">${renderCrossProjectSnapshotTable(snap, diffMap.get(snap.id), group.id)}</div>
    </div>`).join('');
  return `${projectBars}${renderCrossProjectChannelBar(group)}${renderCrossProjectChartShell(group.id)}<div class="cmp-group-grid cols-${Math.min(count, COMPARE_MAX)}" data-group-id="${gid}">${cards}</div>`;
}

// ---------- Header tooltip ----------
function showHeaderTooltip(anchorEl) {
  const full = anchorEl.dataset.full || anchorEl.textContent || '';
  const letter = anchorEl.dataset.letter || '';
  const idx = anchorEl.dataset.idx || '';
  els.headerTooltip.innerHTML = `
    <div class="htt-title">${escapeHtml(letter)}${idx ? ` · 第 ${escapeHtml(idx)} 列` : ''}</div>
    <div>${escapeHtml(full || '—')}</div>
    <div class="htt-close" data-role="htt-close">关闭 ✕</div>
  `;
  els.headerTooltip.classList.remove('hidden');
  const rect = anchorEl.getBoundingClientRect();
  const ttRect = els.headerTooltip.getBoundingClientRect();
  let top = rect.bottom + 6;
  let left = rect.left;
  const vw = window.innerWidth;
  const vh = window.innerHeight;
  if (left + ttRect.width + 8 > vw) left = Math.max(8, vw - ttRect.width - 8);
  if (top + ttRect.height + 8 > vh) top = Math.max(8, rect.top - ttRect.height - 6);
  els.headerTooltip.style.top = `${top}px`;
  els.headerTooltip.style.left = `${left}px`;
}
function hideHeaderTooltip() { els.headerTooltip.classList.add('hidden'); }

// ---------- Admin ----------
function checkAdminSession() { return Boolean(window.powerAuth && window.powerAuth.isAdmin()); }
function setAdminMode(isAdmin) {
  state.isAdmin = Boolean(isAdmin);
  state.serverIsAdmin = state.isAdmin;
  document.body.classList.toggle('is-admin', state.isAdmin);
  if (els.adminBadge) els.adminBadge.classList.toggle('hidden', !state.isAdmin);
  if (!state.isAdmin && state.templateView === 'upload') switchTemplateView('list');
}

// ---------- Events ----------
let _replaceTargetId = null;
function openReplaceFilePicker(id) { _replaceTargetId = id; els.templateInput.click(); }

function bindEvents() {
  els.templateInput.addEventListener('change', (event) => {
    const file = event.target.files[0];
    if (_replaceTargetId) {
      const id = _replaceTargetId;
      _replaceTargetId = null;
      handleTemplateFile(file, { replaceId: id });
    } else {
      handleTemplateFile(file);
    }
    event.target.value = '';
  });
  els.fileInput.addEventListener('change', (event) => { handleCsvFiles(event.target.files); event.target.value = ''; });
  els.fileInputNew.addEventListener('change', (event) => { handleCsvFiles(event.target.files); event.target.value = ''; });
  els.reuploadCsvBtn.addEventListener('click', () => els.fileInputNew.click());

  if (els.dataExportTemplateSelect) {
    els.dataExportTemplateSelect.addEventListener('change', () => {
      state.dataExport.templateId = els.dataExportTemplateSelect.value;
      const template = getDataExportTemplate();
      state.dataExport.files.forEach((item) => {
        item.projectId = template ? template.id : null;
        item.projectName = template ? template.name : null;
        if (item.inputType === 'csv') {
          item.workbookBlob = null;
          item.processedRows = [];
          item.processedMerges = [];
        }
      });
      state.dataExport.activePreviewId = null;
      els.dataExportPreviewBtn.innerHTML = '<span class="material-symbols-outlined">preview</span> 生成在线预览';
      renderDataExportWorkflow();
    });
  }
  if (els.dataExportFileInput) {
    els.dataExportFileInput.addEventListener('change', (event) => {
      handleDataExportFiles(event.target.files);
      event.target.value = '';
    });
  }
  if (els.dataExportReimportBtn) els.dataExportReimportBtn.addEventListener('click', () => els.dataExportFileInput.click());
  if (els.dataExportPreviewBtn) els.dataExportPreviewBtn.addEventListener('click', generateDataExportPreview);
  els.dataExportDestinationRadios.forEach((radio) => {
    radio.addEventListener('change', () => {
      state.dataExport.destination = radio.value;
      setDataExportDestinationStatus('');
      renderDataExportDestination();
    });
  });
  if (els.dataExportChooseFolderBtn) els.dataExportChooseFolderBtn.addEventListener('click', chooseDataExportDirectory);
  if (els.dataExportLocalSaveBtn) els.dataExportLocalSaveBtn.addEventListener('click', saveDataExportLocally);
  if (els.dataExportCloudCreateBtn) els.dataExportCloudCreateBtn.addEventListener('click', () => runCloudExport('new'));
  if (els.dataExportCloudWriteBtn) els.dataExportCloudWriteBtn.addEventListener('click', () => runCloudExport('existing'));
  if (els.dataExportCloudSheetMode) els.dataExportCloudSheetMode.addEventListener('change', updateCloudSheetMode);
  renderDataExportDestination();
  updateCloudSheetMode();
  if (els.dataExportPreviewTabs) {
    els.dataExportPreviewTabs.addEventListener('click', (event) => {
      const button = event.target.closest('[data-data-export-preview]');
      if (!button) return;
      state.dataExport.activePreviewId = button.dataset.dataExportPreview;
      renderDataExportPreview();
    });
  }
  if (els.dataExportDropzone) {
    els.dataExportDropzone.addEventListener('drop', (event) => {
      event.preventDefault();
      if (event.dataTransfer && event.dataTransfer.files.length) handleDataExportFiles(event.dataTransfer.files);
    });
  }

  els.exportBtn.addEventListener('click', runExport);
  els.previewBtn.addEventListener('click', previewProcessed);
  els.downloadBtn.addEventListener('click', downloadProcessed);
  if (els.downloadAllBtn) els.downloadAllBtn.addEventListener('click', downloadAllProcessed);

  document.querySelectorAll('.upload-zone').forEach((zone) => {
    ['dragenter', 'dragover'].forEach((eventName) => {
      zone.addEventListener(eventName, (event) => { event.preventDefault(); zone.classList.add('drag-active'); });
    });
    ['dragleave', 'drop'].forEach((eventName) => {
      zone.addEventListener(eventName, (event) => { event.preventDefault(); zone.classList.remove('drag-active'); });
    });
  });
  // Drop CSV files onto CSV zones
  [els.csvDropzone, els.csvFileInfo].forEach((zone) => {
    if (!zone) return;
    zone.addEventListener('drop', (event) => {
      event.preventDefault();
      if (event.dataTransfer && event.dataTransfer.files && event.dataTransfer.files.length) {
        handleCsvFiles(event.dataTransfer.files);
      }
    });
  });

  // Per-file project selector (delegated change handler on the uploaded-file list)
  if (els.csvFileInfo) {
    els.csvFileInfo.addEventListener('change', (event) => {
      const sel = event.target.closest('select[data-action="ds-project"]');
      if (!sel) return;
      handleDatasetProjectChange(sel.dataset.dsId, sel.value);
    });
    // Prevent a dropdown click from bubbling to any parent click handlers.
    els.csvFileInfo.addEventListener('click', (event) => {
      if (event.target.closest('select[data-action="ds-project"]')) event.stopPropagation();
    });
  }

  els.templateList.addEventListener('click', (event) => {
    const btn = event.target.closest('button[data-action]');
    if (btn) {
      event.stopPropagation();
      const id = btn.dataset.id;
      const action = btn.dataset.action;
      // v76：项目文件夹展开 / 收起
      if (action === 'toggle-group') {
        const key = btn.dataset.groupKey;
        state.templateGroupCollapsed = state.templateGroupCollapsed || {};
        state.templateGroupCollapsed[key] = !state.templateGroupCollapsed[key];
        renderTemplateListPage();
        return;
      }
      if (action === 'use') useTemplate(id);
      else if (action === 'resume') resumeBuilderFromTemplate(id);
      else if (action === 'detail') { state.templateDetailId = id; switchTemplateView('detail'); }
      return;
    }
    const row = event.target.closest('.template-item[data-role="row"]');
    if (row) { state.templateDetailId = row.dataset.id; switchTemplateView('detail'); }
  });

  els.templateDetailBody.addEventListener('click', (event) => {
    const btn = event.target.closest('button[data-action]');
    if (!btn) return;
    const id = btn.dataset.id;
    const action = btn.dataset.action;
    if (action === 'use') useTemplate(id);
    else if (action === 'resume') resumeBuilderFromTemplate(id);
    else if (action === 'download') downloadTemplate(id);
    else if (action === 'rename') { if (!state.isAdmin) { alert('只有管理员可以重命名模板。'); return; } renameTemplate(id); }
    else if (action === 'delete') { if (!state.isAdmin) { alert('只有管理员可以删除模板。'); return; } deleteTemplate(id); }
    else if (action === 'replace') { if (!state.isAdmin) { alert('只有管理员可以上传模板。'); return; } openReplaceFilePicker(id); }
  });

  els.templateDetailBack.addEventListener('click', () => switchTemplateView('list'));
  els.templateUploadBack.addEventListener('click', () => switchTemplateView('list'));
  els.templateNewBtn.addEventListener('click', () => { if (!state.isAdmin) { alert('只有管理员可以上传模板。'); return; } switchTemplateView('upload'); });

  document.querySelectorAll('[data-feature-target]').forEach((button) => {
    button.addEventListener('click', () => openFeaturePage(button.dataset.featureTarget));
  });
  // 待开发入口：置灰但可点，点了给一句提示，不跳转
  document.querySelectorAll('[data-feature-coming-soon]').forEach((button) => {
    button.addEventListener('click', (event) => {
      event.preventDefault();
      showComingSoonToast('该功能正在开发中，敬请期待');
    });
  });
  if (els.templateBuilderDisclosure) {
    // v72：展开前先命名；已命名（本次会话）后恢复正常展开 / 收起
    const builderSummary = els.templateBuilderDisclosure.querySelector('summary');
    if (builderSummary) {
      // v72：展开前先命名；已经有当前项目（本次会话命名的，或刷新前留下的）就直接展开
      builderSummary.addEventListener('click', (event) => {
        if (els.templateBuilderDisclosure.open) return;
        if (hasActiveBuilderProject()) return;
        event.preventDefault();
        openBuilderNameModal();
      });
    }
    els.templateBuilderDisclosure.addEventListener('toggle', async () => {
      if (els.templateBuilderDisclosure.open && els.templateBuilderBody && !state.templateBuilder.ready) await initTemplateBuilder();
    });
  }

  // v72：新建项目命名弹窗
  (function initBuilderNameModal() {
    const modal = document.getElementById('builderNameModal');
    if (!modal) return;
    const input = document.getElementById('builderNameInput');
    const confirmBtn = document.getElementById('builderNameConfirmBtn');
    const cancelBtn = document.getElementById('builderNameCancelBtn');
    if (confirmBtn) confirmBtn.addEventListener('click', submitBuilderName);
    if (cancelBtn) cancelBtn.addEventListener('click', closeBuilderNameModal);
    // v76：项目平铺切换 / 新建项目
    const projectList = document.getElementById('builderProjectList');
    if (projectList) {
      projectList.addEventListener('click', (event) => {
        // v79：每个项目右侧的「项目操作」按钮 → 保存 / 重命名 / 删除
        const more = event.target.closest('[data-project-menu]');
        if (more) {
          event.stopPropagation();
          const menu = document.getElementById('builderProjectMenu');
          const alreadyOpen = menu && !menu.classList.contains('hidden')
            && builderProjectMenuTarget === more.dataset.projectMenu;
          if (alreadyOpen) closeBuilderProjectMenu();
          else openBuilderProjectMenu(more);
          return;
        }
        const chip = event.target.closest('[data-project-id]');
        if (!chip) return;
        const targetId = chip.dataset.projectId || '';
        closeBuilderProjectMenu();
        if (!targetId || targetId === activeBuilderProjectId()) return;
        switchBuilderProject(targetId);
      });
    }
    const projectMenu = document.getElementById('builderProjectMenu');
    if (projectMenu) {
      projectMenu.addEventListener('click', (event) => {
        const action = event.target.closest('[data-project-action]');
        if (!action) return;
        const targetId = builderProjectMenuTarget;
        closeBuilderProjectMenu();
        if (!targetId) return;
        const kind = action.dataset.projectAction;
        if (kind === 'save') saveBuilderProjectNow(targetId);
        else if (kind === 'rename') openBuilderProjectRenameModal(targetId);
        else if (kind === 'delete') openBuilderProjectDeleteModal(targetId);
      });
    }
    // 点空白处 / 按 Esc 收起项目操作菜单
    document.addEventListener('click', (event) => {
      const menu = document.getElementById('builderProjectMenu');
      if (!menu || menu.classList.contains('hidden')) return;
      if (menu.contains(event.target) || (event.target.closest && event.target.closest('[data-project-menu]'))) return;
      closeBuilderProjectMenu();
    });
    document.addEventListener('keydown', (event) => {
      if (event.key !== 'Escape') return;
      closeBuilderProjectMenu();
      closeBuilderProjectRenameModal();
      closeBuilderProjectDeleteModal();
    });
    // 重命名
    const renameModal = document.getElementById('builderProjectRenameModal');
    const renameInput = document.getElementById('builderProjectRenameInput');
    const renameConfirm = document.getElementById('builderProjectRenameConfirmBtn');
    const renameCancel = document.getElementById('builderProjectRenameCancelBtn');
    if (renameConfirm) renameConfirm.addEventListener('click', submitBuilderProjectRename);
    if (renameCancel) renameCancel.addEventListener('click', closeBuilderProjectRenameModal);
    if (renameInput) {
      renameInput.addEventListener('input', () => {
        renameInput.classList.remove('is-invalid');
        const error = document.getElementById('builderProjectRenameError');
        if (error) error.classList.add('hidden');
      });
      renameInput.addEventListener('keydown', (event) => {
        if (event.key === 'Enter') submitBuilderProjectRename();
      });
    }
    if (renameModal) {
      renameModal.addEventListener('click', (event) => {
        if (event.target === renameModal) closeBuilderProjectRenameModal();
      });
    }
    // 删除
    const deleteModal = document.getElementById('builderProjectDeleteModal');
    const deleteConfirm = document.getElementById('builderProjectDeleteConfirmBtn');
    const deleteCancel = document.getElementById('builderProjectDeleteCancelBtn');
    if (deleteConfirm) {
      deleteConfirm.addEventListener('click', () => {
        const id = builderProjectDeleteId;
        closeBuilderProjectDeleteModal();
        if (id) deleteBuilderProject(id);
      });
    }
    if (deleteCancel) deleteCancel.addEventListener('click', closeBuilderProjectDeleteModal);
    if (deleteModal) {
      deleteModal.addEventListener('click', (event) => {
        if (event.target === deleteModal) closeBuilderProjectDeleteModal();
      });
    }
    const projectNewBtn = document.getElementById('builderProjectNewBtn');
    if (projectNewBtn) {
      projectNewBtn.addEventListener('click', () => openBuilderNameModal());
    }
    ensureBuilderProject();
    initActiveBuilderProject();
    renderBuilderProjectBar();
    renderAutoGenEditHint();
    renderConfigGenEditHint();
    modal.addEventListener('click', (event) => {
      if (event.target === modal) closeBuilderNameModal();
    });
    if (input) {
      input.addEventListener('keydown', (event) => {
        if (event.key !== 'Enter') return;
        event.preventDefault();
        submitBuilderName();
      });
      input.addEventListener('input', () => {
        input.classList.remove('is-invalid');
        const error = document.getElementById('builderNameError');
        if (error) error.classList.add('hidden');
      });
    }
  })();
  if (els.samplingChannelLocalFile) {
    // The real handler lives in the sampling-channel block below (it needs the
    // column resolver + row renderer). Keep this guard only to surface the file name.
    els.samplingChannelLocalFile.addEventListener('change', () => {
      const file = els.samplingChannelLocalFile.files && els.samplingChannelLocalFile.files[0];
      if (!file) {
        els.samplingChannelLocalFileName.textContent = '选择本地文档';
        els.samplingChannelLocalFileName.title = '';
      }
    });
  }
  if (els.samplingChannelOnlineToggle && els.samplingChannelOnlineForm) {
    const defaultCsvDataKey = 'sampling_channel_online_draft_v1';
    const rulesStorageKey = 'sampling_channel_rules_v1';
    const columnsStorageKey = 'sampling_channel_columns_v1';

    // ---------- Default rules (static — used when no custom overrides) ----------
    const DEFAULT_RULES = [
      {
        id: 'design_principles', title: '通道设计原则', icon: 'architecture',
        content: '<ul><li>通道兼容 NI 和 QC 采集设备；目标按 2 组 + 1 采集卡设计：NI（2×40+10=90ch），QC（48×2=96ch）</li><li>QC 相比 NI 采样通道更多，部分电源效率的采集通道仅配置在 QC 采集通道上</li><li>受布板面积及走线限制，部分电源网络无法采集，根据实际走线调整布局</li></ul>',
      },
      {
        id: 'priority_guide', title: '优先级说明', icon: 'priority_high',
        content: '<ul><li><strong>必须</strong> — 关键器件的核心电源域，为必须采集项</li><li><strong>合并</strong> — 共同电源域的小电流采集通道，多路合并测量</li><li><strong>可选</strong> — 电流小且稳定的通道，通道冗余时可增加</li><li><strong>不测</strong> — 电流极小无需采集（如上拉电源 / GPIO 参考电源 / 有其他手段测量的通道）</li></ul>',
      },
      {
        id: 'net_naming', title: 'NET 命名规则', icon: 'edit',
        content: '<ul><li>NET+ 电源名字不变，串接电阻后 NET- 更名 <code>NET_L_powerdomain</code></li><li>SOC 电源：NET+ 更名 <code>NET_S_powerdomain</code>，串接电阻后 NET- 电源名字不变</li><li>三明治结构 RF 板上的采样网络需和主板电源网络做命名区分（串 0Ω 电阻更改网络命名）</li></ul>',
      },
      {
        id: 'resistor_selection', title: '采样电阻选取规则', icon: 'straighten',
        content: '<div class="rules-resistor-table-wrap"><table class="rules-resistor-table"><thead><tr><th>电流范围</th><th>推荐阻值</th><th>精度</th><th>压降要求</th></tr></thead><tbody><tr><td>&gt;1000mA</td><td>10mΩ</td><td>&lt;1%</td><td>&lt;20mV</td></tr><tr><td>500mA ~ 1000mA</td><td>20mΩ</td><td>&lt;1%</td><td>&lt;20mV</td></tr><tr><td>200mA ~ 500mA</td><td>50mΩ</td><td>&lt;1%</td><td>&lt;20mV</td></tr><tr><td>100mA ~ 200mA</td><td>100mΩ</td><td>&lt;1%</td><td>&lt;20mV</td></tr><tr><td>50mA ~ 100mA</td><td>200mΩ</td><td>&lt;1%</td><td>&lt;20mV</td></tr><tr><td>10mA ~ 50mA</td><td>500mΩ</td><td>&lt;1%</td><td>&lt;20mV</td></tr></tbody></table></div>',
      },
    ];

    // ---------- Default columns ----------
    const DEFAULT_COLUMNS = [
      { key: 'module', label: '模块' },
      { key: 'sub_module', label: '子模块' },
      { key: 'tiny_module', label: 'tiny模块' },
      { key: 'power_domain', label: 'power domain' },
      { key: 'priority', label: '优先级' },
      { key: 'net', label: 'NET' },
      { key: 'net_plus', label: '采样通道 NET+' },
      { key: 'net_minus', label: '采样通道 NET-' },
      { key: 'resistor', label: '采样电阻' },
      { key: 'resistor_ref', label: '电阻位号' },
      { key: 'qc_channel', label: '采样通道QC' },
      { key: 'dcdc_l1', label: '输入电源-1级_DCDC' },
      { key: 'ldo_l2', label: '输入电源-2级_LDO' },
      { key: 'remark', label: '备注' },
      { key: 'schematic_check', label: '原理图CHECK' },
    ];

    // ---------- Custom rules / columns state ----------
    let customRules = null;    // null = not loaded; array once loaded (may be empty if using defaults)
    let customColumns = null;
    let rulesEditing = false;

    function loadCustomRules() {
      try {
        const raw = localStorage.getItem(rulesStorageKey);
        if (raw) { const arr = JSON.parse(raw); if (Array.isArray(arr) && arr.length) customRules = arr; else customRules = []; }
        else customRules = [];
      } catch { customRules = []; }
    }

    function saveCustomRules(rules) {
      try { localStorage.setItem(rulesStorageKey, JSON.stringify(rules)); } catch { /* ignore */ }
      customRules = rules;
    }

    function loadCustomColumns() {
      try {
        const raw = localStorage.getItem(columnsStorageKey);
        if (raw) { const arr = JSON.parse(raw); if (Array.isArray(arr) && arr.length) customColumns = arr; else customColumns = []; }
        else customColumns = [];
      } catch { customColumns = []; }
    }

    function saveCustomColumns(cols) {
      try { localStorage.setItem(columnsStorageKey, JSON.stringify(cols)); } catch { /* ignore */ }
      customColumns = cols;
    }

    function getActiveRules() {
      if (customRules === null) loadCustomRules();
      return (customRules && customRules.length > 0) ? customRules : DEFAULT_RULES;
    }

    function getSamplingChannelOnlineCols() {
      if (customColumns === null) loadCustomColumns();
      const cols = (customColumns && customColumns.length > 0) ? customColumns.slice() : DEFAULT_COLUMNS.slice();
      // 参考模板 1_电源配置表 已删除「采样通道NI」列：在线表格与导入匹配都不再保留该列
      return cols.filter((col) => !(col && col.key === 'ni_channel'));
    }

    // ---------- Rules rendering ----------
    function renderRulesGrid() {
      const grid = document.getElementById('samplingChannelRulesGrid');
      if (!grid) return;
      const rules = getActiveRules();
      grid.innerHTML = '';
      rules.forEach((rule) => {
        const block = document.createElement('div');
        block.className = 'rules-block';
        block.setAttribute('data-rule-id', rule.id);
        if (rulesEditing) {
          // Title input
          const titleWrap = document.createElement('div');
          titleWrap.className = 'rules-block-title-input';
          const iconSpan = document.createElement('span');
          iconSpan.className = 'material-symbols-outlined';
          iconSpan.style.cssText = 'color:#0ea5e9;font-size:1rem';
          iconSpan.textContent = rule.icon;
          const titleInput = document.createElement('input');
          titleInput.type = 'text';
          titleInput.value = rule.title;
          titleInput.setAttribute('data-rule-field', 'title');
          titleWrap.appendChild(iconSpan);
          titleWrap.appendChild(titleInput);
          block.appendChild(titleWrap);
          // Content: WYSIWYG contenteditable div that renders HTML in-place
          const ceDiv = document.createElement('div');
          ceDiv.className = 'rules-edit-contenteditable';
          ceDiv.setAttribute('contenteditable', 'true');
          ceDiv.setAttribute('data-rule-field', 'content');
          ceDiv.innerHTML = rule.content;
          // Focus hint styles are in CSS
          block.appendChild(ceDiv);
        } else {
          // View mode
          const h4 = document.createElement('h4');
          h4.innerHTML = '<span class="material-symbols-outlined">' + rule.icon + '</span>' + rule.title;
          block.appendChild(h4);
          const contentDiv = document.createElement('div');
          contentDiv.className = 'rules-content';
          contentDiv.innerHTML = rule.content;
          block.appendChild(contentDiv);
        }
        grid.appendChild(block);
      });
    }

    function enterRulesEditMode() {
      if (rulesEditing) return;
      rulesEditing = true;
      renderRulesGrid();
      const editBar = document.getElementById('samplingChannelRulesEditBar');
      if (editBar) editBar.classList.remove('hidden');
    }

    function exitRulesEditMode() {
      if (!rulesEditing) return;
      rulesEditing = false;
      renderRulesGrid();
      const editBar = document.getElementById('samplingChannelRulesEditBar');
      if (editBar) editBar.classList.add('hidden');
    }

    function saveRulesFromEditMode() {
      const grid = document.getElementById('samplingChannelRulesGrid');
      if (!grid) return;
      const rules = getActiveRules();
      const newRules = [];
      const blocks = grid.querySelectorAll('.rules-block');
      blocks.forEach((block) => {
        const id = block.getAttribute('data-rule-id');
        const titleInput = block.querySelector('[data-rule-field="title"]');
        const contentEl = block.querySelector('[data-rule-field="content"]');
        const orig = rules.find((r) => r.id === id) || {};
        newRules.push({
          id: id,
          title: titleInput ? titleInput.value : orig.title,
          icon: orig.icon || 'info',
          content: contentEl ? contentEl.innerHTML : orig.content,
        });
      });
      saveCustomRules(newRules);
      exitRulesEditMode();
    }

    // ---------- Column management ----------
    function openColumnModal() {
      const modal = document.getElementById('samplingChannelColumnModal');
      if (modal) { modal.classList.remove('hidden'); renderColumnList(); }
    }

    function closeColumnModal() {
      const modal = document.getElementById('samplingChannelColumnModal');
      if (modal) modal.classList.add('hidden');
    }

    function renderColumnList() {
      const list = document.getElementById('samplingChannelColumnList');
      if (!list) return;
      const cols = getSamplingChannelOnlineCols();
      list.innerHTML = '';
      cols.forEach((col, idx) => {
        const li = document.createElement('li');
        li.className = 'sc-col-item';
        li.innerHTML =
          '<span class="sc-col-item-drag"><span class="material-symbols-outlined">drag_indicator</span></span>' +
          '<span class="sc-col-key">' + (col.key || '') + '</span>' +
          '<input type="text" value="' + (col.label || '') + '" data-col-label="' + idx + '" placeholder="列显示名" />' +
          '<button type="button" class="sc-col-item-remove" data-remove-col="' + idx + '" title="删除此列"><span class="material-symbols-outlined" style="font-size:1rem">close</span></button>';
        list.appendChild(li);
      });
    }

    function collectColumnsFromModal() {
      const cols = getSamplingChannelOnlineCols();
      const list = document.getElementById('samplingChannelColumnList');
      if (!list) return cols;
      const items = list.querySelectorAll('.sc-col-item');
      const result = [];
      items.forEach((item) => {
        const labelInput = item.querySelector('input[data-col-label]');
        const label = labelInput ? labelInput.value.trim() : '';
        const idx = labelInput ? parseInt(labelInput.getAttribute('data-col-label') || '', 10) : -1;
        const origKey = (idx >= 0 && idx < cols.length) ? cols[idx].key : '';
        // Derive a stable key from label if possible, keep original key
        if (label) {
          result.push({ key: origKey || label.toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_|_$/g, ''), label: label });
        }
      });
      return result;
    }

    function saveColumnsFromModal() {
      const newCols = collectColumnsFromModal();
      if (newCols.length === 0) { alert('至少需要保留一列。'); return; }
      saveCustomColumns(newCols);
      closeColumnModal();
      // Re-render table with new columns, migrate existing row data
      migrateRowsToColumns();
      renderAllSamplingChannelOnlineRows();
    }

    function resetColumnsToDefault() {
      saveCustomColumns([]);
      closeColumnModal();
      migrateRowsToColumns();
      renderAllSamplingChannelOnlineRows();
    }

    function migrateRowsToColumns() {
      const cols = getSamplingChannelOnlineCols();
      const colKeys = cols.map((c) => c.key);
      const newRows = state.samplingChannelOnlineRows.map((oldRow) => {
        const newRow = {};
        colKeys.forEach((k) => { newRow[k] = oldRow[k] || ''; });
        return newRow;
      });
      state.samplingChannelOnlineRows = newRows;
      saveSamplingChannelOnlineDraft();
    }

    function handleColumnListClick(event) {
      const removeBtn = event.target.closest('[data-remove-col]');
      if (removeBtn) {
        const cols = getSamplingChannelOnlineCols();
        const idx = parseInt(removeBtn.getAttribute('data-remove-col'), 10);
        if (isNaN(idx) || idx < 0 || idx >= cols.length) return;
        // Hack: temporarily set customColumns so renderColumnList reflects removal
        const current = collectColumnsFromModal();
        current.splice(idx, 1);
        // Rebuild list with the spliced data
        const list = document.getElementById('samplingChannelColumnList');
        if (list) {
          list.innerHTML = '';
          current.forEach((col, i) => {
            const li = document.createElement('li');
            li.className = 'sc-col-item';
            li.innerHTML =
              '<span class="sc-col-item-drag"><span class="material-symbols-outlined">drag_indicator</span></span>' +
              '<span class="sc-col-key">' + (col.key || '') + '</span>' +
              '<input type="text" value="' + (col.label || '') + '" data-col-label="' + i + '" placeholder="列显示名" />' +
              '<button type="button" class="sc-col-item-remove" data-remove-col="' + i + '" title="删除此列"><span class="material-symbols-outlined" style="font-size:1rem">close</span></button>';
            list.appendChild(li);
          });
        }
      }
    }

    function handleAddColumn() {
      const current = collectColumnsFromModal();
      const newKey = 'col_' + Date.now().toString(36);
      current.push({ key: newKey, label: '' });
      const list = document.getElementById('samplingChannelColumnList');
      if (list) {
        list.innerHTML = '';
        current.forEach((col, i) => {
          const li = document.createElement('li');
          li.className = 'sc-col-item';
          li.innerHTML =
            '<span class="sc-col-item-drag"><span class="material-symbols-outlined">drag_indicator</span></span>' +
            '<span class="sc-col-key">' + (col.key || '') + '</span>' +
            '<input type="text" value="' + (col.label || '') + '" data-col-label="' + i + '" placeholder="列显示名" />' +
            '<button type="button" class="sc-col-item-remove" data-remove-col="' + i + '" title="删除此列"><span class="material-symbols-outlined" style="font-size:1rem">close</span></button>';
          list.appendChild(li);
        });
      }
    }

    // Load saved rules/columns on init
    loadCustomRules();
    loadCustomColumns();
    renderRulesGrid();

    function loadSamplingChannelOnlineDraft() {
      try {
        const raw = localStorage.getItem(defaultCsvDataKey);
        if (raw) {
          const parsed = JSON.parse(raw);
          if (Array.isArray(parsed)) state.samplingChannelOnlineRows = parsed;
        }
      } catch {
        state.samplingChannelOnlineRows = [];
      }
    }

    function saveSamplingChannelOnlineDraft() {
      try {
        localStorage.setItem(defaultCsvDataKey, JSON.stringify(state.samplingChannelOnlineRows));
      } catch { /* quota exceeded — silently fail */ }
    }

    function renderSamplingChannelOnlineEmpty() {
      if (!els.samplingChannelOnlineEmpty) return;
      const hasRows = state.samplingChannelOnlineRows.length > 0;
      els.samplingChannelOnlineEmpty.classList.toggle('hidden', hasRows);
      if (!hasRows && els.samplingChannelOnlineTableWrap) {
        els.samplingChannelOnlineTableWrap.style.maxHeight = '';
      }
    }

    function updateSamplingChannelOnlineRowCount() {
      if (els.samplingChannelOnlineRowCount) {
        els.samplingChannelOnlineRowCount.textContent = String(state.samplingChannelOnlineRows.length);
      }
      // Keep the preview / priority stats / auto-generate button in sync.
      if (typeof scheduleChannelSummaryRefresh === 'function') scheduleChannelSummaryRefresh(0);
    }

    function renderSamplingChannelOnlineRow(rowIndex) {
      if (!els.samplingChannelOnlineBody) return;
      const cols = getSamplingChannelOnlineCols();
      const row = state.samplingChannelOnlineRows[rowIndex];
      if (!row) return;

      const tr = document.createElement('tr');
      tr.setAttribute('data-sc-row', String(rowIndex));

      // Row number
      const tdIdx = document.createElement('td');
      tdIdx.textContent = String(rowIndex + 1);
      tr.appendChild(tdIdx);

      // Data cells
      for (const col of cols) {
        const td = document.createElement('td');
        if (col.key === 'priority') {
          const select = document.createElement('select');
          const options = ['', '必须', '合并', '可选', '不测'];
          for (const opt of options) {
            const optionEl = document.createElement('option');
            optionEl.value = opt;
            optionEl.textContent = opt || '—';
            if ((row[col.key] || '') === opt) optionEl.selected = true;
            select.appendChild(optionEl);
          }
          select.addEventListener('change', () => {
            row[col.key] = select.value;
            saveSamplingChannelOnlineDraft();
            scheduleChannelSummaryRefresh(0);
          });
          td.appendChild(select);
        } else {
          const input = document.createElement('input');
          input.type = 'text';
          input.value = row[col.key] || '';
          input.addEventListener('input', (event) => {
            row[col.key] = event.target.value;
            saveSamplingChannelOnlineDraft();
            scheduleChannelSummaryRefresh();
          });
          td.appendChild(input);
        }
        tr.appendChild(td);
      }

      // Delete button
      const tdDel = document.createElement('td');
      tdDel.className = 'sc-delete-cell';
      const btnDel = document.createElement('button');
      btnDel.type = 'button';
      btnDel.className = 'sc-delete-btn';
      btnDel.innerHTML = '<span class="material-symbols-outlined" style="font-size:1rem">delete</span>';
      btnDel.title = '删除此行';
      btnDel.addEventListener('click', () => {
        deleteSamplingChannelOnlineRow(rowIndex);
      });
      tdDel.appendChild(btnDel);
      tr.appendChild(tdDel);

      els.samplingChannelOnlineBody.appendChild(tr);
    }

    function renderTableHeader() {
      const thead = document.getElementById('samplingChannelOnlineHead');
      const table = document.getElementById('samplingChannelOnlineTable');
      if (!thead || !table) return;
      const cols = getSamplingChannelOnlineCols();
      thead.innerHTML = '';
      const tr = document.createElement('tr');
      // Row number header
      const thIdx = document.createElement('th');
      thIdx.textContent = '#';
      thIdx.style.cssText = 'width:38px;min-width:38px;text-align:center';
      tr.appendChild(thIdx);
      // Column headers
      cols.forEach((col) => {
        const th = document.createElement('th');
        th.textContent = col.label;
        th.style.minWidth = '84px';
        tr.appendChild(th);
      });
      // Delete column header
      const thDel = document.createElement('th');
      thDel.style.cssText = 'width:40px;min-width:40px';
      tr.appendChild(thDel);
      thead.appendChild(tr);
    }

    function renderAllSamplingChannelOnlineRows() {
      if (!els.samplingChannelOnlineBody) return;
      renderTableHeader();
      els.samplingChannelOnlineBody.innerHTML = '';
      for (let i = 0; i < state.samplingChannelOnlineRows.length; i += 1) {
        renderSamplingChannelOnlineRow(i);
      }
      renderSamplingChannelOnlineEmpty();
      updateSamplingChannelOnlineRowCount();
    }

    function addSamplingChannelOnlineRow() {
      const newRow = {};
      const cols = getSamplingChannelOnlineCols();
      for (const col of cols) {
        newRow[col.key] = '';
      }
      state.samplingChannelOnlineRows.push(newRow);
      saveSamplingChannelOnlineDraft();

      // Append just the new row to avoid full re-render
      if (els.samplingChannelOnlineBody && state.samplingChannelOnlineRows.length - 1 >= 0) {
        renderSamplingChannelOnlineRow(state.samplingChannelOnlineRows.length - 1);
        renderSamplingChannelOnlineEmpty();
        updateSamplingChannelOnlineRowCount();
        // Scroll to bottom
        if (els.samplingChannelOnlineTableWrap) {
          els.samplingChannelOnlineTableWrap.scrollTop = els.samplingChannelOnlineTableWrap.scrollHeight;
        }
      }
    }

    function deleteSamplingChannelOnlineRow(rowIndex) {
      if (rowIndex < 0 || rowIndex >= state.samplingChannelOnlineRows.length) return;
      state.samplingChannelOnlineRows.splice(rowIndex, 1);
      saveSamplingChannelOnlineDraft();
      renderAllSamplingChannelOnlineRows();
    }

    function clearSamplingChannelOnlineRows() {
      if (state.samplingChannelOnlineRows.length === 0) return;
      const dirty = hasUnsavedChanges();
      let msg = '确定要清空所有已填写的通道记录吗？此操作不可撤销。';
      if (dirty) msg += '\n\n⚠ 当前有未保存的修改，清空后数据无法恢复。';
      msg += '\n\n请再次确认：清空后数据将永久删除。';
      if (!window.confirm(msg)) return;
      // Two-level confirmation
      if (!window.confirm('再次确认：清空所有 ' + state.samplingChannelOnlineRows.length + ' 行通道记录？')) return;
      state.samplingChannelOnlineRows = [];
      clearSamplingChannelOnlineCache();
      renderAllSamplingChannelOnlineRows();
    }

    function hasUnsavedChanges() {
      try {
        const saved = localStorage.getItem(defaultCsvDataKey);
        const current = JSON.stringify(state.samplingChannelOnlineRows);
        return saved !== current;
      } catch { return true; }
    }

    function clearSamplingChannelOnlineCache() {
      try { localStorage.removeItem(defaultCsvDataKey); } catch { /* ignore */ }
    }

    async function exportSamplingChannelOnlineExcel() {
      if (state.samplingChannelOnlineRows.length === 0) {
        alert('当前没有填写任何通道记录，请先添加行并填写数据。');
        return;
      }

      // Default filename with today's date
      const today = new Date();
      const ds = today.getFullYear() + '-' +
        String(today.getMonth() + 1).padStart(2, '0') + '-' +
        String(today.getDate()).padStart(2, '0');
      const defaultName = '采样通道梳理_' + ds + '.csv';
      const fileName = window.prompt('请输入导出文件名称：', defaultName);
      if (fileName === null) return; // user cancelled

      const cols = getSamplingChannelOnlineCols();
      const header = cols.map((c) => c.label).join(',');
      const csvLines = [header];
      for (const row of state.samplingChannelOnlineRows) {
        const values = cols.map((col) => {
          const v = (row[col.key] || '');
          if (/[",\n\r]/.test(v)) return '"' + v.replace(/"/g, '""') + '"';
          return v;
        });
        csvLines.push(values.join(','));
      }
      const safeName = fileName.endsWith('.csv') ? fileName : fileName + '.csv';
      const blob = new Blob(['\uFEFF' + csvLines.join('\n')], { type: 'text/csv;charset=utf-8;' });

      // Try File System Access API for custom save path
      if (typeof window.showSaveFilePicker === 'function') {
        try {
          const handle = await window.showSaveFilePicker({
            suggestedName: safeName,
            types: [{
              description: 'CSV 文件',
              accept: { 'text/csv': ['.csv'] },
            }],
          });
          const writable = await handle.createWritable();
          await writable.write(blob);
          await writable.close();
          // Clear cache after successful download
          clearSamplingChannelOnlineCache();
          return;
        } catch (err) {
          if (err && err.name === 'AbortError') return; // user cancelled
          // Fall through to fallback
        }
      }

      // Fallback: traditional download
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = safeName;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      // Clear cache after successful download
      clearSamplingChannelOnlineCache();
    }

    function exportSamplingChannelOnlineLark() {
      if (state.samplingChannelOnlineRows.length === 0) {
        alert('当前没有填写任何通道记录，请先添加行并填写数据。');
        return;
      }
      const cols = getSamplingChannelOnlineCols();
      const header = cols.map((c) => c.label);
      const rows = state.samplingChannelOnlineRows.map((row) => {
        return cols.map((col) => (row[col.key] || ''));
      });

      // Build CSV with BOM (Excel-compatible)
      const csvLines = [header.join(',')];
      for (const row of rows) {
        const vals = row.map((v) => {
          const s = String(v || '');
          if (/[",\n\r]/.test(s)) return '"' + s.replace(/"/g, '""') + '"';
          return s;
        });
        csvLines.push(vals.join(','));
      }
      const blob = new Blob(['\uFEFF' + csvLines.join('\n')], { type: 'text/csv;charset=utf-8;' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'sampling-channel-online.csv';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);

      // Clear cache after download
      clearSamplingChannelOnlineCache();

      // Show Feishu import guide
      showFeishuUploadGuide();
    }

    function showFeishuUploadGuide() {
      const overlay = document.createElement('div');
      overlay.className = 'feishu-upload-guide-overlay';
      overlay.innerHTML = '<div class="feishu-upload-guide-card">' +
        '<div class="feishu-upload-guide-icon"><span class="material-symbols-outlined">cloud_upload</span></div>' +
        '<h3>导出完成 · 导入飞书指引</h3>' +
        '<p>文件已下载到本地（<strong>Excel CSV 格式</strong>），请按以下步骤导入飞书：</p>' +
        '<ol>' +
          '<li>打开 <a href="https://bytedance.larkoffice.com/sheets/" target="_blank" rel="noopener">飞书电子表格</a></li>' +
          '<li>点击右上角「新建」→「从本地文件导入」</li>' +
          '<li>选择刚下载的 <code>sampling-channel-online.csv</code></li>' +
          '<li>导入后即可在飞书中查看与协作</li>' +
        '</ol>' +
        '<button type="button" class="template-btn template-btn-primary template-btn-sm feishu-guide-close-btn">知道了</button>' +
      '</div>';
      document.body.appendChild(overlay);
      const closeBtn = overlay.querySelector('.feishu-guide-close-btn');
      closeBtn.addEventListener('click', () => { document.body.removeChild(overlay); });
      overlay.addEventListener('click', (event) => { if (event.target === overlay) document.body.removeChild(overlay); });
    }

    function toggleExportDropdown() {
      const menu = document.getElementById('samplingChannelOnlineExportMenu');
      if (!menu) return;
      const isOpen = !menu.classList.contains('hidden');
      menu.classList.toggle('hidden', isOpen);
      // Close when clicking outside
      if (!isOpen) {
        setTimeout(() => {
          const handler = function (event) {
            const group = document.querySelector('.sampling-channel-export-group');
            if (group && !group.contains(event.target)) {
              menu.classList.add('hidden');
              document.removeEventListener('click', handler);
            }
          };
          document.addEventListener('click', handler);
        }, 0);
      }
    }

    function handleExportFormatClick(event) {
      const item = event.target.closest('[data-export-format]');
      if (!item) return;
      const format = item.getAttribute('data-export-format');
      const menu = document.getElementById('samplingChannelOnlineExportMenu');
      if (menu) menu.classList.add('hidden');
      if (format === 'excel') exportSamplingChannelOnlineExcel();
      else if (format === 'lark') exportSamplingChannelOnlineLark();
    }

    // ================================================================
    // 采样通道梳理 —— 本地文档导入（Excel / CSV）
    // ================================================================
    // Header text is normalized (whitespace / underscores / brackets removed) and then
    // matched against the standard channel fields. Matchers run specific → generic so
    // that e.g. 「采样通道 NET+」 never collapses into 「NET」.
    const SC_FIELD_MATCHERS = [
      { key: 'net_plus', test: (h) => /net\+/.test(h) },
      { key: 'net_minus', test: (h) => /net-/.test(h) || /net−/.test(h) },
      { key: 'qc_channel', test: (h) => /采样通道qc/.test(h) || /qc通道/.test(h) || /^qc/.test(h) },
      { key: 'resistor_ref', test: (h) => /电阻位号|电阻编号|电阻标号|^位号|resistor(ref|no|id)/.test(h) },
      { key: 'resistor', test: (h) => /采样电阻|电阻选型|^电阻|阻值|resistor/.test(h) },
      { key: 'dcdc_l1', test: (h) => /dcdc/.test(h) },
      { key: 'ldo_l2', test: (h) => /ldo/.test(h) },
      { key: 'tiny_module', test: (h) => /tiny|小模块/.test(h) },
      { key: 'sub_module', test: (h) => /子模块|submodule|sub-module/.test(h) },
      { key: 'power_domain', test: (h) => /powerdomain|电源域/.test(h) },
      { key: 'priority', test: (h) => /优先级|priority|重要度/.test(h) },
      { key: 'module', test: (h) => /^模块|模块名/.test(h) },
      { key: 'schematic_check', test: (h) => /原理图|schematic/.test(h) },
      { key: 'remark', test: (h) => /备注|remark|说明|^note$/.test(h) },
      { key: 'net', test: (h) => /^net$|^网络$|^电源网络$|^采样通道$|^通道名$/.test(h) },
    ];

    function normalizeChannelHeader(value) {
      return String(value == null ? '' : value)
        .replace(/\u00a0/g, ' ')
        .replace(/\s+/g, '')
        .replace(/[（）]/g, (m) => (m === '（' ? '(' : ')'))
        .replace(/_/g, '')
        .replace(/[·・]/g, '')
        .replace(/[：:]$/, '')
        .toLowerCase();
    }

    // Excel rich text / CRLF come back from SheetJS as "_x000d_" style escapes; the
    // online grid is single-line, so collapse everything into one clean line.
    function sanitizeChannelText(value) {
      return String(value == null ? '' : value)
        .replace(/_x000d_/gi, '')
        .replace(/_x000a_/gi, ' ')
        .replace(/_x0009_/gi, ' ')
        .replace(/[\r\n\t]+/g, ' ')
        .replace(/\s{2,}/g, ' ')
        .trim();
    }

    function normalizeChannelPriority(value) {
      const text = sanitizeChannelText(value);
      if (!text) return '';
      const compact = text.replace(/\s+/g, '').replace(/[（）]/g, (m) => (m === '（' ? '(' : ')'));
      if (/不测|免测|不采集/.test(compact)) return '不测';
      // 参考模板仍有「必须(QC)」（仅 QC 通道必测），保留原样，不能归并为「必须」——否则 W 列默认 Include 会从 N 变成 Y
      if (/必[须测]\(qc\)/i.test(compact)) return text;
      if (/合并/.test(compact)) return '合并';
      if (/必须|必测/.test(compact)) return '必须';
      if (/可选|选测/.test(compact)) return '可选';
      return text;
    }

    function readFileAsDecodedText(file) {
      return file.arrayBuffer().then((buffer) => {
        let text = new TextDecoder('utf-8').decode(buffer);
        if (text.indexOf('\uFFFD') !== -1) {
          try { text = new TextDecoder('gbk').decode(buffer); } catch { /* keep utf-8 */ }
        }
        return text.replace(/^\uFEFF/, '');
      });
    }

    // Always returns { sheets: [{ name, rows }], resolve(name) } so sheet selection is
    // uniform across csv/xlsx. Detection only reads the first rows of each sheet (a
    // 10MB workbook can hold 5k × 275 QEPM rows we never need for header sniffing).
    async function readChannelFileSheets(file) {
      const fileName = String(file.name || '').toLowerCase();
      if (/\.csv$/.test(fileName)) {
        const text = await readFileAsDecodedText(file);
        let rows;
        if (window.Papa && typeof window.Papa.parse === 'function') {
          rows = (window.Papa.parse(text, { header: false, skipEmptyLines: false }).data) || [];
        } else {
          rows = text.split(/\r?\n/).map((line) => line.split(','));
        }
        return { sheets: [{ name: file.name, rows }], resolve: async () => rows };
      }
      if (typeof XLSX === 'undefined' || !XLSX.utils) {
        throw new Error('Excel 解析库（SheetJS）未加载，请检查网络后刷新页面重试');
      }
      const buffer = await file.arrayBuffer();
      const workbook = XLSX.read(buffer, { type: 'array' });
      const DETECT_ROWS = 40;
      const toMatrix = (sheet, sheetRows) => XLSX.utils.sheet_to_json(sheet, {
        header: 1, raw: false, defval: '', blankrows: false, sheetRows,
      });
      const sheets = workbook.SheetNames.map((sheetName) => ({
        name: sheetName,
        rows: toMatrix(workbook.Sheets[sheetName], DETECT_ROWS),
        truncated: (workbook.Sheets[sheetName] && workbook.Sheets[sheetName]['!ref'])
          ? (XLSX.utils.decode_range(workbook.Sheets[sheetName]['!ref']).e.r + 1) > DETECT_ROWS
          : false,
      }));
      return {
        sheets,
        resolve: async (name) => {
          const hit = sheets.find((sheet) => sheet.name === name);
          const sheet = workbook.Sheets[name];
          if (!sheet || !hit) return [];
          if (!hit.truncated) return hit.rows;
          return toMatrix(sheet);
        },
      };
    }

    function detectChannelHeaderRow(rows) {
      let best = null;
      const scanLimit = Math.min(rows.length, 30);
      for (let r = 0; r < scanLimit; r += 1) {
        const row = rows[r] || [];
        const map = {};
        let matched = 0;
        for (let c = 0; c < row.length; c += 1) {
          const header = normalizeChannelHeader(row[c]);
          if (!header || header.length > 26) continue;
          for (const matcher of SC_FIELD_MATCHERS) {
            if (matcher.test(header)) {
              if (map[matcher.key] === undefined) { map[matcher.key] = c; matched += 1; }
              break;
            }
          }
        }
        const anchored = map.module !== undefined || map.power_domain !== undefined
          || map.net !== undefined || map.net_plus !== undefined;
        if (matched >= 3 && anchored && (!best || matched > best.matched)) {
          best = { rowIndex: r, map, matched };
        }
      }
      return best;
    }

    function buildChannelRowsFromMatrix(rows, headerRowIndex, headerMap) {
      const cols = getSamplingChannelOnlineCols();
      const nameMatcher = (value) => normalizeChannelHeader(value);
      const out = [];
      // 原模板「模块 / 子模块 / tiny模块」是纵向合并单元格，只有块首行有值。
      // 模块块首行往往没有通道（例如「06_BT SOC」独占一行），会被下面的 filled 过滤跳过，
      // 所以合并块语义必须在过滤之前就向下填充，否则后续通道会沿用上一块的模块名。
      const carried = { module: '', sub_module: '', tiny_module: '' };
      for (let r = headerRowIndex + 1; r < rows.length; r += 1) {
        const raw = rows[r] || [];
        const row = {};
        cols.forEach((col) => { row[col.key] = ''; });
        let filled = 0;
        Object.keys(headerMap).forEach((key) => {
          const value = raw[headerMap[key]];
          const text = sanitizeChannelText(value);
          row[key] = text;
          if (text) filled += 1;
        });
        row.priority = normalizeChannelPriority(row.priority);
        if (row.module) {
          carried.module = row.module;
          if (!row.sub_module) { carried.sub_module = ''; carried.tiny_module = ''; }
        }
        if (row.sub_module) {
          carried.sub_module = row.sub_module;
          if (!row.tiny_module) carried.tiny_module = '';
        }
        if (row.tiny_module) carried.tiny_module = row.tiny_module;
        ['module', 'sub_module', 'tiny_module'].forEach((key) => {
          if (!row[key]) row[key] = carried[key];
        });
        if (filled < 2) continue;
        if (!row.module && !row.power_domain && !row.net && !row.net_plus) continue;
        // Guard against a duplicated header row in the middle of the sheet.
        if (/^模块$/.test(nameMatcher(row.module)) || /^子模块$/.test(nameMatcher(row.sub_module))) continue;
        if (/^powerdomain$/.test(nameMatcher(row.power_domain))) continue;
        // Guard against summary / footer rows (合计、总计、Total…).
        if (/^(合计|总计|小计|汇总|总功耗|total|sum)/i.test(row.module)
          || /^(合计|总计|小计|汇总|总功耗|total|sum)/i.test(row.power_domain)) continue;
        out.push(row);
      }
      return out;
    }

    function setLocalImportStatus(text, tone) {
      const statusEl = document.getElementById('samplingChannelLocalStatus');
      if (!statusEl) return;
      statusEl.textContent = text;
      statusEl.dataset.tone = tone || '';
    }

    // Shared by local + cloud import: asks replace/append, then persists & repaints.
    // Returns the applied mode ('replace' | 'append') or null when the user cancels
    // the overwrite prompt and nothing should be applied.
    function applyParsedChannelRows(parsedRows, options) {
      const opts = options || {};
      let mode = 'replace';
      const existing = state.samplingChannelOnlineRows.length;
      if (existing > 0) {
        mode = window.confirm(
          '解析到 ' + parsedRows.length + ' 条通道记录' +
          (opts.sourceLabel ? '（来源：' + opts.sourceLabel + '）' : '') + '。\n\n' +
          '点击「确定」= 覆盖当前 ' + existing + ' 行数据\n' +
          '点击「取消」= 追加到当前数据之后'
        ) ? 'replace' : 'append';
      }
      state.samplingChannelOnlineRows = mode === 'replace'
        ? parsedRows
        : state.samplingChannelOnlineRows.concat(parsedRows);
      saveSamplingChannelOnlineDraft();
      renderAllSamplingChannelOnlineRows();
      renderChannelPreview();
      updateSamplingChannelSectionBadge();
      updateAutoGenAvailability();
      return mode;
    }

    async function handleSamplingChannelLocalFile(file) {
      if (!file) return;
      if (els.samplingChannelLocalFileName) {
        els.samplingChannelLocalFileName.textContent = file.name;
        els.samplingChannelLocalFileName.title = file.name;
      }
      setLocalImportStatus('正在解析文档…', 'loading');
      try {
        const bundle = await readChannelFileSheets(file);
        let best = null;
        for (const sheet of bundle.sheets) {
          const header = detectChannelHeaderRow(sheet.rows);
          if (header && (!best || header.matched > best.header.matched)) {
            best = { header, sheetName: sheet.name };
          }
        }
        if (!best) {
          throw new Error('未识别到采样通道表头（需包含「模块」「power domain」「采样通道 NET+」等字段）');
        }
        const fullRows = await bundle.resolve(best.sheetName);
        const parsedRows = buildChannelRowsFromMatrix(fullRows, best.header.rowIndex, best.header.map);
        if (!parsedRows.length) {
          throw new Error('在「' + best.sheetName + '」中识别到表头，但未解析到有效通道数据');
        }

        const mode = applyParsedChannelRows(parsedRows, { sourceLabel: best.sheetName });

        setLocalImportStatus(
          '已从「' + best.sheetName + '」解析 ' + parsedRows.length + ' 条通道' + (mode === 'append' ? '（追加）' : ''),
          'success'
        );
      } catch (error) {
        console.error(error);
        setLocalImportStatus('解析失败：' + (error.message || '未知错误'), 'error');
        alert('文档解析失败：\n' + (error.message || '未知错误'));
      } finally {
        if (els.samplingChannelLocalFile) els.samplingChannelLocalFile.value = '';
      }
    }

    // ================================================================
    // 采样通道梳理 —— 云文档导入（飞书用户身份 OAuth 授权 + Supabase 代理取数）
    // ================================================================
    // 浏览器只负责跳转飞书授权页、保存 user_access_token / refresh_token 并复用本地导入的解析逻辑；
    // App Secret、授权码换令牌、令牌刷新都在 Supabase Edge Function feishu-sheet-proxy 内完成。
    // 读取数据使用「用户身份」的 user_access_token：当前飞书账号有权限的电子表格都能读，
    // 不需要再把应用机器人加为文档协作者，也不需要修改文档共享范围。
    const CLOUD_IMPORT_TIMEOUT_MS = 30000;
    const FEISHU_AUTH_STORAGE_KEY = 'power_analysis_feishu_oauth_v1';
    const FEISHU_OAUTH_PENDING_KEY = 'power_analysis_feishu_oauth_pending_v1';
    const FEISHU_TOKEN_REFRESH_MARGIN_MS = 60000;
    const CLOUD_IMPORT_DEFAULT_LABEL = '导入';
    const cloudImportState = {
      docToken: '',
      sheetId: '',
      sheets: [],
      busy: false,
      importLabel: CLOUD_IMPORT_DEFAULT_LABEL,
      oauth: { loaded: false, status: 'checking', enabled: false, appId: '', authorizeUrl: '', redirectUri: '', scope: '', error: '' },
    };

    function setCloudImportStatus(text, tone, hint) {
      const statusEl = document.getElementById('samplingChannelCloudStatus');
      if (!statusEl) return;
      statusEl.textContent = text;
      statusEl.dataset.tone = tone || '';
      if (hint) statusEl.title = hint;
      else statusEl.removeAttribute('title');
    }

    function setCloudImportButtonLabel(text) {
      cloudImportState.importLabel = text || CLOUD_IMPORT_DEFAULT_LABEL;
      if (!cloudImportState.busy) {
        const label = document.querySelector('#samplingChannelCloudImportBtn .sc-cloud-import-label');
        if (label) label.textContent = cloudImportState.importLabel;
      }
    }

    function setCloudImportBusy(busy, busyLabel) {
      cloudImportState.busy = !!busy;
      const button = document.getElementById('samplingChannelCloudImportBtn');
      if (button) {
        button.disabled = !!busy;
        button.classList.toggle('is-busy', !!busy);
        const label = button.querySelector('.sc-cloud-import-label');
        if (label) label.textContent = busy ? (busyLabel || '读取中…') : cloudImportState.importLabel;
      }
      updateCloudAuthUi();
    }

    function getCloudProxyEndpoint() {
      const cfg = window.POWER_ANALYSIS_CONFIG || {};
      if (cfg.feishuSheetProxyEndpoint) return String(cfg.feishuSheetProxyEndpoint).trim();
      if (cfg.supabaseUrl) return String(cfg.supabaseUrl).replace(/\/+$/, '') + '/functions/v1/feishu-sheet-proxy';
      return '';
    }

    function cloudProxyHeaders(includeJson) {
      const cfg = window.POWER_ANALYSIS_CONFIG || {};
      const headers = {};
      if (includeJson) headers['content-type'] = 'application/json';
      if (cfg.feishuSheetProxyToken) headers['x-proxy-token'] = String(cfg.feishuSheetProxyToken);
      return headers;
    }

    // 读取代理健康检查信息（含 oauth 配置：appId / authorizeUrl / redirectUri / scope）
    async function fetchCloudProxyConfig() {
      const endpoint = getCloudProxyEndpoint();
      if (!endpoint) throw Object.assign(new Error('未配置云文档代理地址'), { code: 'PROXY_NOT_CONFIGURED' });
      const controller = typeof AbortController === 'function' ? new AbortController() : null;
      const timer = controller ? setTimeout(() => controller.abort(), 8000) : null;
      let response;
      try {
        response = await fetch(endpoint, {
          method: 'GET',
          headers: cloudProxyHeaders(false),
          cache: 'no-store',
          signal: controller ? controller.signal : undefined,
        });
      } catch (error) {
        const isAbort = error && error.name === 'AbortError';
        throw Object.assign(
          new Error(isAbort ? '云文档服务响应超时，请稍后重试' : '无法连接云文档服务（网络异常或请求被拦截）'),
          { code: 'NETWORK' }
        );
      } finally {
        if (timer) clearTimeout(timer);
      }
      const text = await response.text().catch(() => '');
      let data = null;
      if (text) {
        try { data = JSON.parse(text); } catch { data = null; }
      }
      if (!response.ok || !data || data.ok !== true) {
        throw Object.assign(
          new Error((data && (data.message || data.error)) || ('云文档服务返回 HTTP ' + response.status)),
          { code: (data && data.code) || ('HTTP_' + response.status), hint: (data && data.hint) || '', status: response.status }
        );
      }
      return data;
    }

    async function postCloudProxy(payload) {
      const endpoint = getCloudProxyEndpoint();
      if (!endpoint) throw Object.assign(new Error('未配置云文档代理地址'), { code: 'PROXY_NOT_CONFIGURED' });
      const controller = typeof AbortController === 'function' ? new AbortController() : null;
      const timer = controller ? setTimeout(() => controller.abort(), CLOUD_IMPORT_TIMEOUT_MS) : null;
      let response;
      try {
        response = await fetch(endpoint, {
          method: 'POST',
          headers: cloudProxyHeaders(true),
          body: JSON.stringify(payload),
          signal: controller ? controller.signal : undefined,
        });
      } catch (error) {
        const isAbort = error && error.name === 'AbortError';
        throw Object.assign(
          new Error(isAbort ? '云文档服务响应超时，请稍后重试' : '无法连接云文档服务（网络异常或请求被拦截）'),
          { code: 'NETWORK' }
        );
      } finally {
        if (timer) clearTimeout(timer);
      }
      const text = await response.text().catch(() => '');
      let data = null;
      if (text) {
        try { data = JSON.parse(text); } catch { data = null; }
      }
      if (!response.ok || !data || data.ok !== true) {
        const message = (data && (data.message || data.error)) || ('云文档服务返回 HTTP ' + response.status);
        throw Object.assign(new Error(message), {
          code: (data && data.code) || ('HTTP_' + response.status),
          hint: (data && data.hint) || '',
          status: response.status,
        });
      }
      return data;
    }

    function describeCloudImportError(error) {
      const code = error && error.code;
      switch (code) {
        case 'EMPTY':
          return '请先粘贴飞书电子表格链接';
        case 'WIKI':
          return '知识库链接无法直接取数，请在飞书中「在电子表格中打开」后复制 /sheets/ 链接';
        case 'BITABLE':
          return '多维表格暂不支持导入，请使用电子表格链接（…/sheets/xxxx）';
        case 'INVALID':
        case 'INVALID_URL':
          return '链接格式无法识别，请粘贴电子表格链接（…/sheets/xxxx）';
        case 'PROXY_NOT_CONFIGURED':
          return '云文档服务尚未配置飞书应用凭证';
        case 'PROXY_TOKEN_INVALID':
          return '云文档服务校验失败（访问口令不匹配）';
        case 'OAUTH_NOT_CONFIGURED':
          return '云文档服务尚未开启飞书授权，请管理员完成开放平台与 Supabase 配置';
        case 'OAUTH_REDIRECT_MISMATCH':
          return '授权回调地址与服务端配置不一致，请刷新页面后重新授权';
        case 'FEISHU_AUTH_REQUIRED':
          return '飞书授权已失效，请点击「授权飞书账号」重新授权';
        case 'FEISHU_TOKEN_INVALID':
          return '飞书授权已失效，请重新授权';
        case 'FEISHU_SCOPE_FORBIDDEN':
          return '飞书授权缺少「查看电子表格」权限，请重新授权；若仍失败需管理员开通 sheets:spreadsheet:readonly 并发布应用';
        case 'FEISHU_FORBIDDEN':
          return '当前飞书账号无权访问该表格，请确认你本人能在飞书中打开它，或重新授权';
        case 'FEISHU_NOT_FOUND':
          return '未找到该文档或工作表，请确认链接与所选工作表';
        case 'FEISHU_APP_UNAVAILABLE':
          return '当前飞书账号没有该应用的使用权限，请联系应用管理员';
        case 'FEISHU_CREDENTIAL_INVALID':
          return '飞书应用凭证无效，请联系管理员检查 FEISHU_APP_ID / FEISHU_APP_SECRET';
        case 'FEISHU_NETWORK':
        case 'OAUTH_NETWORK':
          return '无法连接飞书服务，请稍后重试';
        case 'EMPTY_SHEET':
          return '该工作表中没有可读取的数据';
        case 'EMPTY_SPREADSHEET':
          return '该表格中没有可读取的工作表';
        case 'NO_HEADER':
          return '未识别到采样通道表头，可切换下方工作表重试';
        case 'NO_ROWS':
          return '识别到表头但未解析到有效通道数据';
        default:
          return (error && error.message) ? error.message : '云文档导入失败';
      }
    }

    // 已有明确用户文案的错误属于预期业务状态（链接不合法、未授权、无权限、空表等），
    // 由界面状态提示用户处理，不写入 console.error 以免干扰问题排查。
    function isExpectedCloudImportError(error) {
      const code = error && error.code;
      return Boolean(code) && [
        'EMPTY', 'WIKI', 'BITABLE', 'INVALID', 'INVALID_URL',
        'PROXY_NOT_CONFIGURED', 'PROXY_TOKEN_INVALID', 'OAUTH_NOT_CONFIGURED', 'OAUTH_REDIRECT_MISMATCH',
        'FEISHU_AUTH_REQUIRED', 'FEISHU_TOKEN_INVALID', 'FEISHU_SCOPE_FORBIDDEN', 'FEISHU_FORBIDDEN',
        'FEISHU_NOT_FOUND', 'FEISHU_APP_UNAVAILABLE', 'FEISHU_CREDENTIAL_INVALID', 'FEISHU_NETWORK', 'OAUTH_NETWORK',
        'EMPTY_SHEET', 'EMPTY_SPREADSHEET', 'NO_HEADER', 'NO_ROWS'
      ].indexOf(code) !== -1;
    }

    // Accepts a full Feishu/Lark sheet URL or a bare spreadsheet token.
    // Returns { token, sheetId } or { error } describing why it could not parse.
    function parseCloudDocLink(rawValue) {
      const raw = String(rawValue == null ? '' : rawValue).trim();
      if (!raw) return { error: 'EMPTY' };
      if (/^[A-Za-z0-9]{16,}$/.test(raw)) return { token: raw, sheetId: '' };
      let url;
      try {
        url = new URL(/^https?:\/\//i.test(raw) ? raw : 'https://' + raw);
      } catch (error) {
        return { error: 'INVALID' };
      }
      const path = url.pathname || '';
      if (/\/wiki\//.test(path)) return { error: 'WIKI' };
      if (/\/(?:base|bitable)\//.test(path)) return { error: 'BITABLE' };
      const match = path.match(/\/(?:sheets|spreadsheets)\/([A-Za-z0-9]{10,})/);
      if (!match) return { error: 'INVALID' };
      const sheetId = url.searchParams.get('sheet') || url.searchParams.get('sheetId') || '';
      return { token: match[1], sheetId };
    }

    // ---------- 飞书用户授权（OAuth）本地状态 ----------
    function readFeishuAuth() {
      try {
        const raw = localStorage.getItem(FEISHU_AUTH_STORAGE_KEY);
        if (!raw) return null;
        const data = JSON.parse(raw);
        if (!data || typeof data !== 'object' || !data.accessToken) return null;
        return data;
      } catch (error) {
        return null;
      }
    }

    function writeFeishuAuth(auth) {
      try { localStorage.setItem(FEISHU_AUTH_STORAGE_KEY, JSON.stringify(auth)); } catch (error) { /* ignore */ }
    }

    function clearFeishuAuth() {
      try { localStorage.removeItem(FEISHU_AUTH_STORAGE_KEY); } catch (error) { /* ignore */ }
    }

    function isAccessTokenFresh(auth) {
      return !!(auth && auth.accessToken && Number(auth.accessExpiresAt || 0) - Date.now() > FEISHU_TOKEN_REFRESH_MARGIN_MS);
    }

    function isRefreshTokenFresh(auth) {
      return !!(auth && auth.refreshToken && (!auth.refreshExpiresAt || Number(auth.refreshExpiresAt) - Date.now() > FEISHU_TOKEN_REFRESH_MARGIN_MS));
    }

    function hasUsableFeishuAuth(auth) {
      return isAccessTokenFresh(auth) || isRefreshTokenFresh(auth);
    }

    function buildFeishuAuthFromTokens(data, user) {
      const raw = data || {};
      const now = Date.now();
      const expiresIn = Number(raw.expiresIn) || 7200;
      const refreshTokenExpiresIn = Number(raw.refreshTokenExpiresIn) || 0;
      const refreshToken = String(raw.refreshToken || '');
      const refreshExpiresAt = Number(raw.refreshExpiresAt) || (refreshToken && refreshTokenExpiresIn ? now + refreshTokenExpiresIn * 1000 : 0);
      return {
        accessToken: String(raw.accessToken || ''),
        refreshToken: refreshToken,
        accessExpiresAt: Number(raw.expiresAt) || now + expiresIn * 1000,
        refreshExpiresAt: refreshExpiresAt,
        scope: String(raw.scope || ''),
        user: user || null,
        updatedAt: now,
      };
    }

    function readOAuthPending() {
      try {
        const raw = sessionStorage.getItem(FEISHU_OAUTH_PENDING_KEY);
        if (!raw) return null;
        const data = JSON.parse(raw);
        return data && typeof data === 'object' ? data : null;
      } catch (error) {
        return null;
      }
    }

    async function loadFeishuOAuthConfig(force) {
      if (!force && cloudImportState.oauth.loaded) return cloudImportState.oauth;
      cloudImportState.oauth = { loaded: false, status: 'checking', enabled: false, appId: '', authorizeUrl: '', redirectUri: '', scope: '', error: '' };
      updateCloudAuthUi();
      try {
        const data = await fetchCloudProxyConfig();
        const oauth = (data && data.oauth) || {};
        cloudImportState.oauth = {
          loaded: true,
          status: 'ok',
          enabled: !!oauth.enabled,
          appId: String(oauth.appId || ''),
          authorizeUrl: String(oauth.authorizeUrl || 'https://accounts.feishu.cn/open-apis/authen/v1/authorize'),
          redirectUri: String(oauth.redirectUri || ''),
          scope: String(oauth.scope || ''),
          error: '',
        };
      } catch (error) {
        console.warn('load feishu oauth config failed', error);
        cloudImportState.oauth = {
          loaded: true,
          status: 'error',
          enabled: false,
          appId: '',
          authorizeUrl: '',
          redirectUri: '',
          scope: '',
          error: describeCloudImportError(error),
        };
      }
      updateCloudAuthUi();
      return cloudImportState.oauth;
    }

    function updateCloudAuthUi() {
      const wrap = document.getElementById('samplingChannelCloudAuth');
      const statusEl = document.getElementById('samplingChannelCloudAuthStatus');
      const authBtn = document.getElementById('samplingChannelCloudAuthBtn');
      const signoutBtn = document.getElementById('samplingChannelCloudSignoutBtn');
      if (!wrap || !statusEl || !authBtn) return;
      const oauth = cloudImportState.oauth || {};
      const auth = readFeishuAuth();
      let state = 'none';
      let text = '未授权飞书账号';
      let authLabel = '授权飞书账号';
      let hint = '';
      if (!oauth.loaded || oauth.status === 'checking') {
        state = 'checking';
        text = '正在检查飞书授权…';
      } else if (oauth.status === 'error') {
        state = 'error';
        text = '云文档服务暂不可用';
        hint = oauth.error || '无法连接云文档服务，可点击重试';
      } else if (!oauth.enabled) {
        state = 'error';
        text = '云文档服务尚未开启飞书授权';
        hint = '需在 Supabase 为 feishu-sheet-proxy 配置 FEISHU_OAUTH_REDIRECT_URI 并重新部署';
      } else if (auth && hasUsableFeishuAuth(auth)) {
        state = 'authorized';
        const name = (auth.user && (auth.user.name || auth.user.enName)) || '';
        text = name ? ('已授权：' + name) : '已授权飞书账号';
        authLabel = '重新授权';
        hint = '当前以你的飞书账号身份读取电子表格；令牌约 2 小时有效，会自动续期';
      } else if (auth) {
        state = 'expired';
        text = '授权已过期，请重新授权';
        authLabel = '重新授权';
        hint = '飞书登录态约 2 小时有效、离线刷新凭证最长 7 天，过期后需重新授权';
      } else {
        hint = '首次导入需跳转飞书授权页；授权后可直接读取你有权限的电子表格，无需修改文档共享设置';
      }
      wrap.dataset.state = state;
      statusEl.textContent = text;
      if (hint) statusEl.title = hint; else statusEl.removeAttribute('title');
      authBtn.textContent = authLabel;
      authBtn.disabled = !!cloudImportState.busy || (oauth.loaded && oauth.status === 'ok' && !oauth.enabled);
      if (signoutBtn) {
        signoutBtn.classList.toggle('hidden', !auth);
        signoutBtn.disabled = !!cloudImportState.busy;
      }
    }

    function makeOAuthState() {
      try {
        const bytes = new Uint8Array(16);
        crypto.getRandomValues(bytes);
        return Array.prototype.map.call(bytes, (byte) => ('0' + byte.toString(16)).slice(-2)).join('');
      } catch (error) {
        return 'st' + Date.now().toString(36) + Math.random().toString(36).slice(2, 10);
      }
    }

    async function startFeishuOAuth(pendingUrl) {
      if (cloudImportState.busy) return;
      setCloudImportStatus('正在前往飞书授权页…', 'loading');
      let oauth;
      try {
        oauth = await loadFeishuOAuthConfig(true);
      } catch (error) {
        oauth = cloudImportState.oauth;
      }
      if (!oauth || !oauth.enabled) {
        const isNetwork = oauth && oauth.status === 'error';
        setCloudImportStatus(
          isNetwork ? ('无法连接云文档服务：' + (oauth.error || '网络异常')) : '云文档服务尚未开启飞书授权，需管理员先完成开放平台与 Supabase 配置',
          'error',
          isNetwork ? '' : '需配置 FEISHU_OAUTH_REDIRECT_URI 并重新部署 feishu-sheet-proxy'
        );
        updateCloudAuthUi();
        return;
      }
      const state = makeOAuthState();
      const pending = {
        state: state,
        url: String(pendingUrl || '').trim(),
        redirectUri: oauth.redirectUri,
        returnHash: (location.hash && location.hash.indexOf('#/') === 0) ? location.hash : '#/breakdown-template',
        createdAt: Date.now(),
      };
      try { sessionStorage.setItem(FEISHU_OAUTH_PENDING_KEY, JSON.stringify(pending)); } catch (error) { /* ignore */ }
      try {
        const authorize = new URL(oauth.authorizeUrl || 'https://accounts.feishu.cn/open-apis/authen/v1/authorize');
        authorize.searchParams.set('client_id', oauth.appId);
        authorize.searchParams.set('redirect_uri', oauth.redirectUri);
        authorize.searchParams.set('state', state);
        if (oauth.scope) authorize.searchParams.set('scope', oauth.scope);
        location.assign(authorize.toString());
      } catch (error) {
        console.error(error);
        try { sessionStorage.removeItem(FEISHU_OAUTH_PENDING_KEY); } catch (e) { /* ignore */ }
        setCloudImportStatus('无法发起飞书授权：' + (error.message || '未知错误'), 'error');
        updateCloudAuthUi();
      }
    }

    async function handleFeishuOAuthCallback() {
      const params = new URLSearchParams(location.search || '');
      if (!params.has('code') && !params.has('error')) return;
      const code = params.get('code') || '';
      const errorParam = params.get('error') || '';
      const state = params.get('state') || '';
      const pending = readOAuthPending();
      try { sessionStorage.removeItem(FEISHU_OAUTH_PENDING_KEY); } catch (error) { /* ignore */ }
      // 清掉地址栏里的 code / state，并回到发起授权前的功能页（#/breakdown-template）
      history.replaceState(null, '', location.pathname + (location.hash || ''));
      if (pending && pending.returnHash && location.hash !== pending.returnHash) location.hash = pending.returnHash;
      if (!pending || !state || state !== pending.state) {
        setCloudImportStatus('飞书授权回调校验失败，请重新点击「授权飞书账号」', 'error');
        updateCloudAuthUi();
        return;
      }
      if (errorParam) {
        setCloudImportStatus(errorParam === 'access_denied' ? '已取消飞书授权，未授予任何权限' : ('飞书授权失败：' + errorParam), 'error');
        updateCloudAuthUi();
        return;
      }
      if (!code) {
        setCloudImportStatus('飞书授权回调缺少授权码，请重新授权', 'error');
        updateCloudAuthUi();
        return;
      }
      setCloudImportStatus('正在完成飞书授权…', 'loading');
      try {
        const data = await postCloudProxy({ action: 'exchange', code: code, redirectUri: pending.redirectUri || '' });
        const auth = buildFeishuAuthFromTokens(data.tokens, data.user || null);
        if (!auth.accessToken) throw Object.assign(new Error('飞书授权未返回访问令牌'), { code: 'OAUTH_TOKEN_FAILED' });
        writeFeishuAuth(auth);
        updateCloudAuthUi();
        const who = auth.user && (auth.user.name || auth.user.enName);
        setCloudImportStatus('飞书授权成功' + (who ? '：' + who : '') + (pending.url ? '，正在继续导入…' : ''), 'success');
        if (pending.url) {
          const input = document.getElementById('samplingChannelCloudUrl');
          if (input) input.value = pending.url;
          await beginCloudImport(pending.url);
        }
      } catch (error) {
        console.error(error);
        setCloudImportStatus('飞书授权失败：' + describeCloudImportError(error), 'error', error && error.hint);
        updateCloudAuthUi();
      }
    }

    function handleCloudAuthButton() {
      if (cloudImportState.busy) return;
      const input = document.getElementById('samplingChannelCloudUrl');
      const url = input ? String(input.value || '').trim() : '';
      const auth = readFeishuAuth();
      // 重新授权：先清掉旧令牌，再走授权页；输入框里有链接时授权成功后自动继续导入
      if (auth) {
        clearFeishuAuth();
        updateCloudAuthUi();
      }
      startFeishuOAuth(url);
    }

    function signOutFeishu() {
      if (cloudImportState.busy) return;
      clearFeishuAuth();
      resetCloudSheetPicker();
      setCloudImportStatus('已退出飞书授权，本地保存的令牌已清除', '');
      updateCloudAuthUi();
    }

    // ---------- 用 user_access_token 调代理（含自动刷新） ----------
    async function refreshFeishuAuth(auth) {
      if (!auth || !auth.refreshToken) {
        clearFeishuAuth();
        updateCloudAuthUi();
        throw Object.assign(new Error('飞书授权已过期，请重新授权'), { code: 'FEISHU_AUTH_REQUIRED', hint: '请点击「授权飞书账号」重新完成授权。' });
      }
      let data;
      try {
        data = await postCloudProxy({ action: 'refresh', refreshToken: auth.refreshToken });
      } catch (error) {
        if (error && (error.code === 'FEISHU_AUTH_REQUIRED' || error.code === 'FEISHU_TOKEN_INVALID')) {
          clearFeishuAuth();
          updateCloudAuthUi();
        }
        throw error;
      }
      const next = buildFeishuAuthFromTokens(data.tokens, auth.user || null);
      if (!next.accessToken) throw Object.assign(new Error('刷新飞书授权失败：未返回访问令牌'), { code: 'OAUTH_TOKEN_FAILED' });
      writeFeishuAuth(next);
      updateCloudAuthUi();
      return next;
    }

    async function callFeishuWithAuth(payload) {
      let auth = readFeishuAuth();
      if (!auth || !hasUsableFeishuAuth(auth)) {
        if (auth) clearFeishuAuth();
        updateCloudAuthUi();
        throw Object.assign(new Error('飞书账号尚未授权或授权已过期，请重新授权'), { code: 'FEISHU_AUTH_REQUIRED', hint: '请点击「授权飞书账号」重新完成授权。' });
      }
      if (!isAccessTokenFresh(auth)) auth = await refreshFeishuAuth(auth);
      let data;
      try {
        data = await postCloudProxy(Object.assign({}, payload, {
          accessToken: auth.accessToken,
          refreshToken: auth.refreshToken || '',
        }));
      } catch (error) {
        if (error && error.code === 'FEISHU_AUTH_REQUIRED') {
          clearFeishuAuth();
          updateCloudAuthUi();
        }
        throw error;
      }
      // 服务端发现 access_token 失效时会自动刷新一次，并在响应里返回轮换后的 tokens
      if (data && data.tokens) {
        const next = buildFeishuAuthFromTokens(data.tokens, auth.user || null);
        if (next.accessToken) {
          writeFeishuAuth(next);
          updateCloudAuthUi();
        }
      }
      return data;
    }

    // ---------- 选表 + 读取 + 覆盖/追加 ----------
    function renderCloudSheetPicker(sheets, selectedSheetId) {
      const wrap = document.getElementById('samplingChannelCloudSheetPicker');
      const select = document.getElementById('samplingChannelCloudSheetSelect');
      if (!wrap || !select) return;
      const visible = (Array.isArray(sheets) ? sheets : []).filter((sheet) => sheet && !sheet.hidden && sheet.sheetId);
      if (visible.length <= 1) {
        wrap.classList.add('hidden');
        select.innerHTML = '';
        return;
      }
      select.innerHTML = visible.map((sheet) => {
        const label = String(sheet.title || sheet.sheetId)
          + (sheet.rowCount ? '（' + sheet.rowCount + ' 行' + (sheet.columnCount ? ' × ' + sheet.columnCount + ' 列' : '') + '）' : '');
        return '<option value="' + escapeHtml(sheet.sheetId) + '" title="' + escapeHtml(label) + '">' + escapeHtml(label) + '</option>';
      }).join('');
      const target = visible.find((sheet) => sheet.sheetId === selectedSheetId);
      select.value = (target || visible[0]).sheetId;
      wrap.classList.remove('hidden');
    }

    function resetCloudSheetPicker() {
      cloudImportState.docToken = '';
      cloudImportState.sheetId = '';
      cloudImportState.sheets = [];
      const wrap = document.getElementById('samplingChannelCloudSheetPicker');
      const select = document.getElementById('samplingChannelCloudSheetSelect');
      if (wrap) wrap.classList.add('hidden');
      if (select) select.innerHTML = '';
      setCloudImportButtonLabel(CLOUD_IMPORT_DEFAULT_LABEL);
    }

    function handleCloudImportFailure(error) {
      const code = error && error.code;
      if (code === 'FEISHU_AUTH_REQUIRED' || code === 'FEISHU_TOKEN_INVALID') {
        clearFeishuAuth();
        resetCloudSheetPicker();
        updateCloudAuthUi();
      }
      setCloudImportStatus('导入失败：' + describeCloudImportError(error), 'error', error && error.hint);
    }

    async function readCloudSheet(docToken, sheetId, sheetTitle) {
      if (cloudImportState.busy) return;
      setCloudImportBusy(true, '读取中…');
      setCloudImportStatus('正在读取工作表「' + (sheetTitle || sheetId) + '」…', 'loading');
      try {
        const data = await callFeishuWithAuth({ action: 'read', spreadsheetToken: docToken, sheetId: sheetId });
        const values = Array.isArray(data.values) ? data.values : [];
        const sheetMeta = data.sheet || {};
        cloudImportState.sheetId = sheetMeta.sheetId || sheetId;
        if (Array.isArray(data.sheets) && data.sheets.length) {
          cloudImportState.sheets = data.sheets;
          renderCloudSheetPicker(data.sheets, cloudImportState.sheetId);
        }
        if (!values.length) throw Object.assign(new Error('empty'), { code: 'EMPTY_SHEET' });
        const header = detectChannelHeaderRow(values);
        if (!header) throw Object.assign(new Error('no header'), { code: 'NO_HEADER' });
        const parsedRows = buildChannelRowsFromMatrix(values, header.rowIndex, header.map);
        if (!parsedRows.length) throw Object.assign(new Error('no rows'), { code: 'NO_ROWS' });
        const title = sheetMeta.title || sheetTitle || '云文档';
        const mode = applyParsedChannelRows(parsedRows, { sourceLabel: title });
        setCloudImportButtonLabel(CLOUD_IMPORT_DEFAULT_LABEL);
        setCloudImportStatus(
          '已从「' + title + '」导入 ' + parsedRows.length + ' 条通道' + (mode === 'append' ? '（追加）' : ''),
          'success'
        );
      } catch (error) {
        if (!isExpectedCloudImportError(error)) console.error(error);
        handleCloudImportFailure(error);
      } finally {
        setCloudImportBusy(false);
      }
    }

    async function beginCloudImport(linkOverride) {
      if (cloudImportState.busy) return;
      let oauth = cloudImportState.oauth || {};
      if (!oauth.loaded || oauth.status === 'error') oauth = await loadFeishuOAuthConfig(true);
      if (!oauth.enabled) {
        const isNetwork = oauth.status === 'error';
        setCloudImportStatus(
          isNetwork ? ('无法连接云文档服务：' + (oauth.error || '网络异常')) : '云文档服务尚未开启飞书授权，需管理员先完成开放平台与 Supabase 配置',
          'error',
          isNetwork ? '' : '需配置 FEISHU_OAUTH_REDIRECT_URI 并重新部署 feishu-sheet-proxy'
        );
        updateCloudAuthUi();
        return;
      }
      const input = document.getElementById('samplingChannelCloudUrl');
      const rawLink = linkOverride != null ? String(linkOverride) : String((input && input.value) || '');
      const direct = parseCloudDocLink(rawLink);
      if (direct.error || !direct.token) {
        setCloudImportStatus(describeCloudImportError({ code: direct.error || 'EMPTY' }), 'error');
        if (input && (direct.error === 'EMPTY' || !direct.error)) input.focus();
        return;
      }
      const auth = readFeishuAuth();
      if (!hasUsableFeishuAuth(auth)) {
        // 未授权或授权过期：带着这条链接跳转飞书授权页，回调换到令牌后自动继续导入
        if (auth) clearFeishuAuth();
        updateCloudAuthUi();
        await startFeishuOAuth(rawLink);
        return;
      }
      const sheetPicker = document.getElementById('samplingChannelCloudSheetPicker');
      const sheetSelect = document.getElementById('samplingChannelCloudSheetSelect');
      const selectingSheet = sheetPicker && !sheetPicker.classList.contains('hidden')
        && cloudImportState.docToken === direct.token && sheetSelect && sheetSelect.value;
      if (selectingSheet) {
        const target = cloudImportState.sheets.find((sheet) => sheet && sheet.sheetId === sheetSelect.value) || null;
        await readCloudSheet(direct.token, sheetSelect.value, target ? target.title : '');
        return;
      }

      // 第一次点击新链接：先用 meta 取工作表列表，让用户选表
      setCloudImportBusy(true, '读取表列表…');
      setCloudImportStatus('正在读取工作表列表…', 'loading');
      try {
        const data = await callFeishuWithAuth({ action: 'meta', spreadsheetToken: direct.token });
        const sheets = Array.isArray(data.sheets) ? data.sheets : [];
        const visible = sheets.filter((sheet) => sheet && !sheet.hidden && sheet.sheetId);
        cloudImportState.docToken = direct.token;
        cloudImportState.sheetId = '';
        cloudImportState.sheets = sheets;
        if (!visible.length) throw Object.assign(new Error('该表格中没有可见的工作表'), { code: 'EMPTY_SPREADSHEET' });
        const preferred = visible.find((sheet) => sheet.sheetId === direct.sheetId) || visible[0];
        if (visible.length === 1) {
          renderCloudSheetPicker(sheets, preferred.sheetId);
          setCloudImportBusy(false);
          await readCloudSheet(direct.token, preferred.sheetId, preferred.title);
          return;
        }
        renderCloudSheetPicker(sheets, preferred.sheetId);
        cloudImportState.sheetId = preferred.sheetId;
        setCloudImportButtonLabel('读取所选工作表');
        setCloudImportStatus('读取到 ' + visible.length + ' 个工作表，请选择后点击「读取所选工作表」', 'success');
      } catch (error) {
        if (!isExpectedCloudImportError(error)) console.error(error);
        handleCloudImportFailure(error);
      } finally {
        setCloudImportBusy(false);
      }
    }


    // ================================================================
    // 采样通道梳理 —— 通道列表预览 + 优先级统计
    // ================================================================
    const SC_PRIORITY_GROUPS = [
      { key: 'must', label: '必测', tone: 'must' },
      { key: 'merge', label: '合并', tone: 'merge' },
      { key: 'optional', label: '可选', tone: 'optional' },
      { key: 'skip', label: '不测', tone: 'skip' },
      { key: 'unlabeled', label: '未标注', tone: 'muted' },
    ];
    const SC_PREVIEW_MAX_ROWS = 500;
    // 通道列表预览的优先级筛选：'' 表示全部，否则为 SC_PRIORITY_GROUPS 的 key
    let scPreviewFilter = '';

    function samplingChannelPriorityGroup(value) {
      const text = String(value == null ? '' : value).trim();
      if (!text) return 'unlabeled';
      if (/^不测/.test(text)) return 'skip';
      if (/^合并/.test(text)) return 'merge';
      if (/^可选/.test(text)) return 'optional';
      if (/^必须|^必测/.test(text)) return 'must';
      return 'unlabeled';
    }

    function updateSamplingChannelSectionBadge() {
      const badge = document.getElementById('samplingChannelSectionBadge');
      if (!badge) return;
      const count = state.samplingChannelOnlineRows.length;
      badge.textContent = count > 0 ? '已录入 ' + count + ' 个通道' : '待录入';
      badge.classList.toggle('is-filled', count > 0);
    }

    function renderChannelPreview() {
      const wrap = document.getElementById('samplingChannelPreview');
      const head = document.getElementById('samplingChannelPreviewHead');
      const body = document.getElementById('samplingChannelPreviewBody');
      const statsEl = document.getElementById('samplingChannelPreviewStats');
      if (!wrap || !head || !body || !statsEl) return;

      const rows = state.samplingChannelOnlineRows;
      if (!rows.length) {
        wrap.classList.add('hidden');
        head.innerHTML = '';
        body.innerHTML = '';
        statsEl.innerHTML = '';
        return;
      }
      wrap.classList.remove('hidden');
      const cols = getSamplingChannelOnlineCols();

      const counts = { must: 0, merge: 0, optional: 0, skip: 0, unlabeled: 0 };
      rows.forEach((row) => { counts[samplingChannelPriorityGroup(row.priority)] += 1; });
      // 仅当筛选 key 非法时回到「全部」；计数为 0 的分类允许选中并展示空结果
      const validFilters = ['', 'must', 'merge', 'optional', 'skip', 'unlabeled'];
      if (validFilters.indexOf(scPreviewFilter) === -1) scPreviewFilter = '';

      const statChip = (filter, tone, label, count, title) => {
        const active = scPreviewFilter === filter;
        return '<button type="button" class="sc-stat sc-stat-' + tone + (active ? ' is-active' : '') + '"'
          + ' data-sc-filter="' + filter + '" aria-pressed="' + (active ? 'true' : 'false') + '" title="' + title + '">'
          + label + ' <b>' + count + '</b></button>';
      };
      statsEl.innerHTML = statChip('', 'total', '通道总数', rows.length, '显示全部通道')
        + SC_PRIORITY_GROUPS.filter((group) => group.key !== 'unlabeled' || counts.unlabeled > 0)
          .map((group) => statChip(group.key, group.tone, group.label, counts[group.key], '点击只看「' + group.label + '」通道，再点一次或点「通道总数」恢复'))
          .join('');

      head.innerHTML = '<tr><th class="sc-preview-idx">#</th>'
        + cols.map((col) => '<th>' + escapeHtml(col.label) + '</th>').join('')
        + '</tr>';

      // 筛选后的行（保留原始行号，方便与全量表对照）
      const listed = rows
        .map((row, index) => ({ row: row || {}, idx: index + 1 }))
        .filter((item) => !scPreviewFilter || samplingChannelPriorityGroup(item.row.priority) === scPreviewFilter);

      if (!listed.length) {
        body.innerHTML = '<tr><td class="sc-preview-idx">—</td><td colspan="' + cols.length
          + '" class="sc-preview-more">没有匹配当前筛选条件的通道</td></tr>';
        return;
      }

      const limit = Math.min(listed.length, SC_PREVIEW_MAX_ROWS);
      const html = [];
      for (let i = 0; i < limit; i += 1) {
        const item = listed[i];
        const row = item.row;
        const cells = cols.map((col) => {
          const value = row[col.key] == null ? '' : String(row[col.key]);
          if (!value) return '<td class="sc-preview-empty">—</td>';
          if (col.key === 'priority') {
            return '<td><span class="sc-preview-prio sc-preview-prio-' + samplingChannelPriorityGroup(value) + '">'
              + escapeHtml(value) + '</span></td>';
          }
          return '<td title="' + escapeHtml(value) + '">' + escapeHtml(value) + '</td>';
        }).join('');
        html.push('<tr><td class="sc-preview-idx">' + item.idx + '</td>' + cells + '</tr>');
      }
      body.innerHTML = html.join('');
      if (listed.length > limit) {
        body.innerHTML += '<tr><td class="sc-preview-idx">…</td><td colspan="' + cols.length
          + '" class="sc-preview-more">仅展示前 ' + limit + ' 行，当前筛选共 ' + listed.length + ' 行（生成的模板包含全部数据）</td></tr>';
      }
    }

    let scSummaryTimer = null;
    // Set once a template has been generated; cleared as soon as the channel data changes.
    let autoGenDone = false;
    function scheduleChannelSummaryRefresh(delay = 220) {
      if (scSummaryTimer) clearTimeout(scSummaryTimer);
      scSummaryTimer = setTimeout(() => {
        scSummaryTimer = null;
        autoGenDone = false;
        renderChannelPreview();
        updateSamplingChannelSectionBadge();
        updateAutoGenAvailability();
        // 通道数据变了：已生成的文件还在，但标记为「通道已变化，建议重新生成」
        if (typeof renderAutoGen === 'function') renderAutoGen();
      }, delay);
    }

    // ================================================================
    // 拆解模板自动生成（SheetJS，纯前端）
    // ================================================================
    const AUTO_GEN_PROJECT_KEY = 'sampling_channel_project_name_v1';
    const BREAKDOWN_SHEET_NAMES = ['0-封面', '1_电源配置表', '2_电源信息表', '3_功耗采集数据表', '4-统计', '5-测试原始数据', '6-QEPM原始数据', '附录-DOU测试场景'];
    // 模板结构版本标记：对齐 DoraG 参考模板（3_功耗采集数据表 24 列，含采样通道 NI）
    const TEMPLATE_LAYOUT_VERSION = 'v3-24col';

    // 1_电源配置表 A-O（15 列，不含采样通道NI）
    const POWER_CONFIG_HEADERS = ['模块', '子模块', 'tiny模块', 'power domain', '优先级', 'NET', '采样通道 NET+', '采样通道 NET-', '采样电阻', '电阻位号', '采样通道QC', '输入电源-1级_DCDC', '输入电源-2级_LDO', '备注', '原理图CHECK'];
    const POWER_CONFIG_FIELDS = ['module', 'sub_module', 'tiny_module', 'power_domain', 'priority', 'net', 'net_plus', 'net_minus', 'resistor', 'resistor_ref', 'qc_channel', 'dcdc_l1', 'ldo_l2', 'remark', 'schematic_check'];

    // 3_功耗采集数据表 A-X（24 列，含采样通道 NI）
    const ACQ_HEADERS = ['模块', '子模块', 'tiny模块', 'power domain', '优先级', '采样通道', '采样通道 NET+', '采样通道 NET-', '采样电阻\n_mΩ', '电阻编号', '采样通道\nQC', '采样通道\nNI', '采样通道编号\n（QEPM）', '模块', '', '', '输入电源-1级_DCDC', '', '输入电源-2级_LDO', '', 'Total \nEfficiency', 'Power @VBATT\nmW', 'Include \nin Sum?', 'Power in Sum\n(mW)'];
    const ACQ_COL_WIDTHS = [{ wch: 14 }, { wch: 14 }, { wch: 16 }, { wch: 22 }, { wch: 10 }, { wch: 18 }, { wch: 24 }, { wch: 24 }, { wch: 10 }, { wch: 12 }, { wch: 13 }, { wch: 13 }, { wch: 22 }, { wch: 11 }, { wch: 11 }, { wch: 11 }, { wch: 18 }, { wch: 11 }, { wch: 18 }, { wch: 11 }, { wch: 13 }, { wch: 15 }, { wch: 13 }, { wch: 15 }];
    const ACQ_SUB_HEADERS = ['', '', '', '', '', '', '', '', '', '', '', '', '', 'Vavg(V)', 'Iavg(mA)', 'Pavg(mW)', 'DCDC', 'Efficiency', 'LDO', 'Efficiency', '', '', '', ''];

    const POWER_CONFIG_NOTES = [
      '通道设计原则：',
      '1、通道兼容NI和QC采集设备；目标按照2组+1采集卡设计：NI（2*40+10=90ch），QC（48*2=96ch）；',
      '2、QC相比NI采样通道更多，有些电源效率的采集通道仅配置在QC采集通道上；',
      '3、受布板面积以及走线限制，有些电源网络无法采集，根据实际走线情况调整布局；',
      '必测项：关键器件的核心电源域为必须采集项',
      '合并项：共同电源域的小电流采集通道',
      '可选项：电流小且稳定的电流采集通道，在有通道冗余时可选择增加通道；',
      '不测项：电源前后级输入输出仅测一端（输入/输出，以负载输出为主）；电流非常小没必要采集的电流采集通道：如上拉电源/GPIO参考电源/有其他手段测量的小电流通道；',
    ].join('\n');

    // SMPS 固定数据：[SMPS 名, PMIC, Type, Voltage (V)]（PMIC 在原模板里是跨行合并，这里已展开到每一行）
    const SC_SMPS_LIBRARY = [
      ['S1A', 'PMAR2130', '', '0P728'],
      ['S2A', 'PMAR2130', '', '0P728'],
      ['S3A', 'PMAR2130', '', '0P728'],
      ['S4A', 'PMAR2130', '', '0P952'],
      ['S5A', 'PMAR2130', '', '1P88'],
      ['S6A', 'PMAR2130', '', '0P752'],
      ['S7A', 'PMAR2130', '', '0P728'],
      ['S8A', 'PMAR2130', '', '0P752'],
      ['S9A', 'PMAR2130', '', '0P728'],
      ['S10A', 'PMAR2130', '', '0P892'],
      ['VBOB', 'RT6160A', '', ''],
      ['MV_BUCK', 'KTB8399NEDAA-TR', '', '1P8'],
      ['DEV_1P8', 'SGM6029CYG/TR', '', '1P8'],
      ['VPH_PWR_BOOST_BYP', 'HL7603AWL05', '', '3P3'],
      ['WLAN_0P9V', 'HL7594KWL09', '', '0P9'],
      ['VBUCK_0P8', 'BES2800YP', '', '0P8'],
      ['VBUCK_1P1', 'BES2800YP', '', '1P1'],
      ['VBUCK_1P8', 'BES2800YP', '', '1P8'],
      ['VCLASSD', 'BES2800YP', '', ''],
    ];

    // LDO 固定数据：[LDO 名, PMIC, Type, Voltage (V), V_In（DCDC）, Voltage (V), V_In (V), V_Out (V)]
    const SC_LDO_LIBRARY = [
      ['L1A', 'PMAR2130', '', '0P912V', 'S4A', '0P952', 0.952, 0.912],
      ['L2A', 'PMAR2130', '', '3P08V', 'VBOB', '', 3.3, 3.08],
      ['L3A', 'PMAR2130', '', '1P2V', 'MV_BUCK', '1P3', 1.3, 1.2],
      ['L4A', 'PMAR2130', '', '1P25V', 'MV_BUCK', '1P3', 1.3, 1.25],
      ['L5A', 'PMAR2130', '', '1P128V', 'MV_BUCK', '1P3', 1.3, 1.128],
      ['L6A', 'PMAR2130', '', '0P6V', 'S10A', '0P892', 0.892, 0.6],
      ['L7A', 'PMAR2130', '', '1P8V', 'S5A', '1P88', 1.88, 1.8],
      ['L8A', 'PMAR2130', '', '0P88V', 'S5A', '1P88', 1.88, 0.88],
      ['L9A', 'PMAR2130', '', '0P728V', 'S10A', '0P892', 0.892, 0.728],
      ['L10A', 'PMAR2130', '', '2P952V', 'VBOB', '', 3.3, 2.952],
      ['L11A', 'PMAR2130', '', '0P752V', 'S4A', '0P952', 0.952, 0.752],
      ['L12A', 'PMAR2130', '', '1P8V', 'S5A', '1P88', 1.88, 1.8],
      ['L13A', 'PMAR2130', '', '1P8V', 'VBOB', '', 3.3, 1.8],
      ['L14A', 'PMAR2130', '', '1P8V', 'S5A', '1P88', 1.88, 1.8],
      ['L15A', 'PMAR2130', '', '1P8V', 'S5A', '1P88', 1.88, 1.8],
      ['L16A', 'PMAR2130', '', '', 'VBOB', '', 3.3, ''],
      ['L17A', 'PMAR2130', '', '3P2V', 'VBOB', '', 3.3, 3.2],
      ['L18A', 'PMAR2130', '', '1P2V', 'MV_BUCK', '1P3', 1.3, 1.2],
      ['VMIC1', 'BES2800YP', '', '3P3', 'VPH', '', 3.8, 1.8],
      ['VMIC2', 'BES2800YP', '', '3P3', 'VPH', '', 3.8, 1.8],
      ['VUSB', 'BES2800YP', '', '', 'VPH', '', 3.8, 3.3],
      ['VSENSOR', 'BES2800YP', '', '1P8', 'VPH', '', 3.8, 1.8],
      ['CAM1_DVDD', 'SGM2045-1 #1', '', '1P1', 'MV_BUCK', '1P3', 1.3, 1.1],
      ['CAM1_AVDD', 'SGM2045-1 #2', '', '2P8', 'VBOB', '', 3.3, 2.8],
      ['CAM1_IOVDD', 'SGM2045-1 #3', '', '1P8', 'VBOB', '', 3.3, 1.8],
      ['VSENSOR_2V8', 'SGM2045-1 #4', '', '2P8', 'VPH', '', 3.8, 2.8],
      ['RF_SWITCH_VDD_1P8', 'SGM2045-1 #5', '', '1P8', 'VPH', '', 3.8, 1.8],
    ];

    // 模板里 7 个负载点（1/10/100/1000/2500/4000/10000 mA）的效率占位值都是 0.8，按实测再改
    const SC_SMPS_LOADS = [1, 10, 100, 1000, 2500, 4000, 10000];
    const SC_SMPS_DEFAULT_EFF = 0.8;

    // 项目里的 rail 名（如 VREG_S9A_0P728V）与模板短名（如 S9A）对齐：命中名字最长的那个
    function scMatchPowerLibrary(name, library) {
      const key = String(name || '').trim().toUpperCase();
      if (!key) return null;
      let best = null;
      let bestLength = 0;
      library.forEach((item) => {
        const libKey = String(item[0] || '').trim().toUpperCase();
        if (!libKey || key.indexOf(libKey) === -1) return;
        if (libKey.length > bestLength) {
          best = item;
          bestLength = libKey.length;
        }
      });
      return best;
    }

    // 2_电源信息表 的行数据：项目里用到的 rail 优先（VLOOKUP 靠它命中），
    // 命中模板行时把 PMIC / Type / Voltage 等固定数据带过来；模板剩余行按原顺序补在后面。
    function scBuildPowerRows(names, library, fallbackLibrary) {
      const rows = [];
      const usedNames = new Set();
      names.forEach((name) => {
        // 先在本表（SMPS / LDO）里找，找不到再跨表找静态信息（如 VMIC1 在模板里挂在 LDO 区）
        const match = scMatchPowerLibrary(name, library)
          || (fallbackLibrary ? scMatchPowerLibrary(name, fallbackLibrary) : null);
        if (match) usedNames.add(match[0]);
        rows.push({ name: String(name || ''), lib: match });
      });
      library.forEach((item) => {
        if (usedNames.has(item[0])) return;
        rows.push({ name: item[0], lib: item });
      });
      return rows.length ? rows : [{ name: '', lib: null }];
    }

    function scText(row, key) {
      const raw = row ? row[key] : '';
      return raw == null ? '' : String(raw).trim();
    }

    function scSheetValue(row, key) {
      const text = sanitizeChannelText(scText(row, key));
      if (!text) return '';
      if (key === 'resistor' && NUMERIC_RE.test(text)) return Number(text);
      return text;
    }

    function scQepmChannelName(row) {
      const channel = scText(row, 'qc_channel');
      const minus = scText(row, 'net_minus');
      if (!channel) return '';
      if (!minus || minus === '-') return channel;
      return channel + '_' + minus;
    }

    function scUniqueValues(rows, key) {
      const seen = new Set();
      const out = [];
      rows.forEach((row) => {
        const value = scText(row, key);
        if (!value || value === '-' || seen.has(value)) return;
        seen.add(value);
        out.push(value);
      });
      return out;
    }

    function scSheetFromAoa(aoa, options = {}) {
      const sheet = XLSX.utils.aoa_to_sheet(aoa);
      if (options.cols) sheet['!cols'] = options.cols;
      if (options.merges && options.merges.length) sheet['!merges'] = options.merges;
      return sheet;
    }

    function scFileName(projectName) {
      const safe = String(projectName || '').trim()
        .replace(/[\\/:*?"<>|]+/g, '_')
        .replace(/\s+/g, '_') || '新项目';
      const now = new Date();
      const ds = now.getFullYear()
        + String(now.getMonth() + 1).padStart(2, '0')
        + String(now.getDate()).padStart(2, '0');
      return safe + '_功耗拆解数据处理模板_' + ds + '.xlsx';
    }

    // 写文件：SheetJS 社区版（xlsx@0.18.5）不写样式，所以样式导出走 ExcelJS；
    // 读取/解析仍然用 SheetJS 与 xlsx-populate。这里把 buildBreakdownWorkbook 产出的
    // 工作表（含 st 样式描述、!merges、!cols、!rows、!freeze）翻译成 ExcelJS 工作簿。
    // v70：只负责把工作簿渲染成 xlsx Blob 并返回，不再自动触发下载（下载由用户点按钮主动发起）
    async function scBuildWorkbookBlob(workbook) {
      const Library = typeof ExcelJS !== 'undefined' ? ExcelJS : null;
      if (!Library || !Library.Workbook) {
        // 没有 ExcelJS 时退回 SheetJS 的二进制输出（样式会丢失，但内容完整）
        const buffer = XLSX.write(workbook, { bookType: 'xlsx', type: 'array', compression: true });
        const plainBlob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        return { styled: false, size: plainBlob.size, blob: plainBlob };
      }
      const SC_THIN = { style: 'thin' };
      const toExcelStyle = (st) => {
        const style = {
          font: {
            name: st.name || '宋体',
            size: st.size || 10,
            bold: !!st.bold,
            color: { argb: st.color || 'FF000000' },
          },
        };
        if (st.fill) style.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: st.fill } };
        if (st.border) {
          style.border = { top: SC_THIN, left: SC_THIN, bottom: SC_THIN, right: SC_THIN };
        }
        return style;
      };

      const out = new Library.Workbook();
      // 打开时强制重算，公式单元格没有缓存值也能立刻出结果
      out.calcProperties = out.calcProperties || {};
      out.calcProperties.fullCalcOnLoad = true;

      workbook.SheetNames.forEach((name) => {
        const source = workbook.Sheets[name];
        const target = out.addWorksheet(name);
        if (!source || !source['!ref']) return;
        const range = XLSX.utils.decode_range(source['!ref']);
        for (let r = range.s.r; r <= range.e.r; r++) {
          for (let c = range.s.c; c <= range.e.c; c++) {
            const cell = source[XLSX.utils.encode_cell({ r, c })];
            if (!cell) continue;
            const dest = target.getCell(r + 1, c + 1);
            if (cell.f) dest.value = { formula: String(cell.f).replace(/^=/, '') };
            else if (cell.v !== undefined && cell.v !== null && cell.v !== '') dest.value = cell.v;
            // 全表统一：水平居中 + 垂直居中
            // （ExcelJS 的垂直居中值是 'middle'，写盘时会归一成 OOXML 的 vertical="center"）
            dest.alignment = {
              horizontal: 'center',
              vertical: 'middle',
              wrapText: !!(cell.st && cell.st.wrap),
            };
            if (cell.st) {
              const style = toExcelStyle(cell.st);
              if (style.fill) dest.fill = style.fill;
              dest.font = style.font;
              if (style.border) dest.border = style.border;
            }
            if (cell.z) dest.numFmt = cell.z;
          }
        }
        (source['!cols'] || []).forEach((col, index) => {
          if (col && col.wch) target.getColumn(index + 1).width = col.wch;
        });
        (source['!rows'] || []).forEach((row, index) => {
          if (row && row.hpt) target.getRow(index + 1).height = row.hpt;
        });
        (source['!merges'] || []).forEach((merge) => {
          try {
            target.mergeCells(merge.s.r + 1, merge.s.c + 1, merge.e.r + 1, merge.e.c + 1);
          } catch (error) {
            console.warn('merge skipped', name, error && error.message);
          }
        });
        if (source['!freeze']) {
          try {
            const anchor = XLSX.utils.decode_cell(source['!freeze']);
            target.views = [{ state: 'frozen', xSplit: anchor.c, ySplit: anchor.r, topLeftCell: source['!freeze'] }];
          } catch (error) {
            console.warn('freeze skipped', name, error && error.message);
          }
        }
      });

      const buffer = await out.xlsx.writeBuffer();
      const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      return { styled: true, size: blob.size, blob: blob };
    }

    function buildQepmSheetAoa(channelNames) {
      const parts = [['', 'Start Time:', '', 'Duration:', '', 'Time Precision:', '', 'Time Adjustment:', '', 'Target Size:', '']];
      parts.push([]);
      const header = ['Time Offset'];
      const epmRow = [''];
      channelNames.forEach((name, index) => {
        header.push(name + '_I', name + '_P', name + '_V');
        const base = index * 32;
        epmRow.push('EPM' + base + '.0', 'EPM' + base + '.0P', 'EPM' + (base + 1) + '.0');
      });
      header.push('System Messages');
      epmRow.push('serverMessages');
      parts.push(header);
      if (channelNames.length) parts.push(epmRow);
      return parts;
    }

    function buildBreakdownWorkbook(rows, projectName) {
      const channels = rows.filter((row) => Object.keys(row).some((key) => scText(row, key) !== ''));
      const projectLabel = String(projectName || '').trim() || '新项目';
      const today = new Date();
      const dateLabel = today.getFullYear() + '-' + String(today.getMonth() + 1).padStart(2, '0')
        + '-' + String(today.getDate()).padStart(2, '0');
      const workbook = XLSX.utils.book_new();

      const totalRows = channels.length;
      const lastDataRow = 3 + totalRows;              // 3_功耗采集数据表 的最后一条数据行
      const dcdcNames = scUniqueValues(channels, 'dcdc_l1');
      const ldoNames = scUniqueValues(channels, 'ldo_l2');
      const modules = scUniqueValues(channels, 'module');
      // 6-QEPM原始数据 只列出有效采样通道（跳过 '-' / 空通道），按 QC 通道号去重；
      // 参考模板 DoraG 为 91 个通道 + System Messages 列，5/6 表列宽必须完全一致。
      const channelNames = [];
      const seenQcChannels = new Set();
      channels.forEach((row) => {
        const qc = scText(row, 'qc_channel');
        if (!qc || qc === '-' || seenQcChannels.has(qc)) return;
        const name = scQepmChannelName(row);
        if (!name || name === '-' || seenQcChannels.has(name)) return;
        seenQcChannels.add(qc);
        channelNames.push(name);
      });

      // 2_电源信息表 的行数据：项目 rail + 模板固定数据（DCDC / LDO 两个子表的全部行）
      const smpsRowDefs = scBuildPowerRows(dcdcNames, SC_SMPS_LIBRARY, SC_LDO_LIBRARY);
      const ldoRowDefs = scBuildPowerRows(ldoNames, SC_LDO_LIBRARY, SC_SMPS_LIBRARY);

      // 2_电源信息表 的行布局：3_功耗采集数据表 的 VLOOKUP 区间必须与之精确对齐
      const smpsFirst = 8;
      const smpsLast = smpsFirst + smpsRowDefs.length - 1;
      const ldoTitleRow = smpsLast + 2;
      const ldoHeadRow = ldoTitleRow + 1;
      const ldoFirst = ldoHeadRow + 1;
      const ldoLast = ldoFirst + ldoRowDefs.length - 1;
      const smpsLookup = `'2_电源信息表'!$B$${smpsFirst}:$M$${smpsLast}`;
      const ldoLookup = `'2_电源信息表'!$B$${ldoFirst}:$I$${ldoLast}`;
      // 3_功耗采集数据表的整列区间（Power in Sum / Pavg / Power@VBATT / 模块 / 子模块）
      const rngW = `'3_功耗采集数据表'!$W$4:$W$${lastDataRow}`;
      const rngX = `'3_功耗采集数据表'!$X$4:$X$${lastDataRow}`;
      const rngV = `'3_功耗采集数据表'!$V$4:$V$${lastDataRow}`;
      const rngP = `'3_功耗采集数据表'!$P$4:$P$${lastDataRow}`;
      const rngA = `'3_功耗采集数据表'!$A$4:$A$${lastDataRow}`;
      const rngB = `'3_功耗采集数据表'!$B$4:$B$${lastDataRow}`;

      // 写入公式单元格：SheetJS 的 f 属性不能带前导 "="，且必须落在 !ref 范围内
      const applyFormulas = (sheet, cells) => {
        let maxR = 0;
        let maxC = 0;
        cells.forEach((item) => {
          const addr = XLSX.utils.decode_cell(item.addr);
          sheet[item.addr] = { t: item.t || 'n', f: String(item.f).replace(/^=/, '') };
          maxR = Math.max(maxR, addr.r);
          maxC = Math.max(maxC, addr.c);
        });
        const range = XLSX.utils.decode_range(sheet['!ref'] || 'A1');
        if (maxR > range.e.r) range.e.r = maxR;
        if (maxC > range.e.c) range.e.c = maxC;
        sheet['!ref'] = XLSX.utils.encode_range(range);
        return sheet;
      };
      // 数字格式：与原模板保持一致的显示（效率用百分比，功率用两位小数）
      const formatRange = (sheet, cols, firstRow, lastRow, fmt) => {
        if (!sheet) return;
        cols.forEach((col) => {
          for (let r = firstRow; r <= lastRow; r++) {
            const cell = sheet[col + r];
            if (cell) cell.z = fmt;
          }
        });
      };
      // 按行列号写值，便于构造行号精确对齐的表格（1-based，与 Excel 行号一致）
      const put = (grid, r, c, value) => {
        while (grid.length < r) grid.push([]);
        const target = grid[r - 1];
        while (target.length < c) target.push(null);
        target[c - 1] = value;
      };

      // ---------- 样式层：按原模板 DoraG_功耗拆解数据处理模板V1.0.xlsx 的取色还原 ----------
      // 原模板用到的主题色/填充色（openpyxl 从 xl/styles.xml 读出的 ARGB）
      const SC_COLOR = {
        teal: 'FF00D6B9',        // A/B/C 模块区
        yellow: 'FFFFF2CC',      // 需要人工填写的输入区
        green: 'FFC6DEB5',       // 公式计算区（效率）
        orange: 'FFFBE5D6',      // LDO 电压输入区
        channelA: 'FF00B0F0',    // 采样通道号码
        channelB: 'FF14C0FF',    // 采样通道 NET-
        channelAlt: 'FFB3D600',  // 相邻板卡/模块分组的交替色
        headerGray: 'FFD0CFCF',  // 3 表表头
        headerBlue: 'FFE1EAFF',  // 1 表表头
        sectionBlue: 'FFB4C7E7', // 4 表小节标题
        gray: 'FFBFBFBF',        // 2 表表头
        red: 'FFFF0000',         // 2 表 SMPS 小节标题
        white: 'FFFFFFFF',
        black: 'FF000000',
        fontDark: 'FF1F2329',
      };

      // 单元格样式描述（自定义 st 字段，写文件时翻译成 xlsx-populate 的 style 对象）
      const scStyle = (options) => ({
        fill: options.fill || '',
        bold: !!options.bold,
        color: options.color || SC_COLOR.black,
        size: options.size || 10,
        name: options.name || '宋体',
        h: options.h || 'center',
        v: options.v || 'center',
        wrap: !!options.wrap,
        border: options.border !== false,
      });

      const ensureCell = (sheet, r, c) => {
        const addr = XLSX.utils.encode_cell({ r: r - 1, c: c - 1 });
        let cell = sheet[addr];
        if (!cell) {
          cell = { t: 's', v: '' };
          sheet[addr] = cell;
        }
        const range = XLSX.utils.decode_range(sheet['!ref'] || 'A1');
        if (r - 1 > range.e.r) range.e.r = r - 1;
        if (c - 1 > range.e.c) range.e.c = c - 1;
        sheet['!ref'] = XLSX.utils.encode_range(range);
        return cell;
      };

      const styleCell = (sheet, r, c, style) => {
        if (!sheet || !style) return;
        const cell = ensureCell(sheet, r, c);
        cell.st = Object.assign({}, cell.st || {}, style);
      };

      const styleRange = (sheet, firstRow, firstCol, lastRow, lastCol, style) => {
        for (let r = firstRow; r <= lastRow; r++) {
          for (let c = firstCol; c <= lastCol; c++) styleCell(sheet, r, c, style);
        }
      };

      // 把相邻且“上级列 + 本列”相同的行纵向合并（原模板 A/B/C 列就是这种块状合并）
      const mergeRepeatedRows = (sheet, firstRow, lastRow, col, keyCols) => {
        if (!sheet || lastRow <= firstRow) return;
        const merges = sheet['!merges'] || (sheet['!merges'] = []);
        const cellText = (r, c) => {
          const cell = sheet[XLSX.utils.encode_cell({ r: r - 1, c: c - 1 })];
          return cell && cell.v !== undefined && cell.v !== null ? String(cell.v).trim() : '';
        };
        const keyOf = (r) => keyCols.map((c) => cellText(r, c)).join('\u0000');
        let start = firstRow;
        for (let r = firstRow + 1; r <= lastRow + 1; r++) {
          const currentKey = keyOf(r - 1);
          const ended = r > lastRow || keyOf(r) !== currentKey;
          if (!ended) continue;
          const runValue = cellText(start, col);
          if (r - 1 > start && runValue && runValue !== '-') {
            merges.push({ s: { r: start - 1, c: col - 1 }, e: { r: r - 2, c: col - 1 } });
          }
          start = r;
        }
      };

      // 行高（点）与列宽（字符）：原模板表头行偏高、数据行 25
      const setRowHeight = (sheet, row, height) => {
        if (!sheet) return;
        const rows = sheet['!rows'] || (sheet['!rows'] = []);
        while (rows.length < row) rows.push(null);
        rows[row - 1] = Object.assign({}, rows[row - 1] || {}, { hpt: height });
      };

      // 优先级条件配色：必须 / 合并 / 不测 / 可选 各一色，方便一眼看出哪些通道要测
      const SC_PRIORITY_FILL = {
        必须: 'FFD9ECFF',
        必测: 'FFD9ECFF',
        合并: 'FFFFF2CC',
        不测: 'FFF2F2F2',
        可选: 'FFEDE7F6',
      };

      // ---------- 0-封面（对齐参考模板：项目 / 拆分场景 / 软件版本） ----------
      const cover = [];
      put(cover, 7, 1, '项目：');
      put(cover, 7, 2, projectLabel);
      put(cover, 8, 1, '拆分场景：');
      put(cover, 8, 2, '模板');
      put(cover, 9, 1, '软件版本：');
      put(cover, 9, 2, '-');
      workbook.SheetNames.push('0-封面');
      workbook.Sheets['0-封面'] = scSheetFromAoa(cover, {
        cols: [{ wch: 14 }, { wch: 22 }, { wch: 14 }, { wch: 14 }],
        merges: [{ s: { r: 0, c: 0 }, e: { r: 0, c: 3 } }, { s: { r: 1, c: 0 }, e: { r: 1, c: 3 } },
          { s: { r: 2, c: 0 }, e: { r: 2, c: 3 } }, { s: { r: 3, c: 0 }, e: { r: 3, c: 3 } }, { s: { r: 4, c: 0 }, e: { r: 4, c: 3 } }],
      });

      // ---------- 1_电源配置表（纯数据，无公式；A-O 15 列，不含 NI） ----------
      const configAoa = [[POWER_CONFIG_NOTES], POWER_CONFIG_HEADERS];
      channels.forEach((row) => {
        configAoa.push(POWER_CONFIG_FIELDS.map((key) => scSheetValue(row, key)));
      });
      workbook.SheetNames.push('1_电源配置表');
      workbook.Sheets['1_电源配置表'] = scSheetFromAoa(configAoa, {
        cols: [{ wch: 14 }, { wch: 14 }, { wch: 16 }, { wch: 22 }, { wch: 10 }, { wch: 24 }, { wch: 26 }, { wch: 26 }, { wch: 10 }, { wch: 12 }, { wch: 14 }, { wch: 18 }, { wch: 18 }, { wch: 30 }, { wch: 18 }],
        merges: [{ s: { r: 0, c: 0 }, e: { r: 0, c: 14 } }],
      });

      // ---------- 2_电源信息表（SMPS / LDO 效率，供 3 表 VLOOKUP） ----------
      const infoGrid = [];
      put(infoGrid, 1, 1, '1. Battery Information');
      ['Battery Type', 'Vbat (V)', 'Vsys (V)', 'Vbat to Vsys Efficiency']
        .forEach((label, i) => put(infoGrid, 2, i + 1, label));
      ['Single Cell', 4, 4, 1].forEach((value, i) => put(infoGrid, 3, i + 1, value));

      put(infoGrid, 5, 1, '2. SMPS Information(效率需更新)');
      ['PMIC', 'SMPS', 'Type', 'Voltage (V)'].forEach((label, i) => put(infoGrid, 6, i + 1, label));
      put(infoGrid, 6, 5, 'Efficiency by Load (mA)');
      put(infoGrid, 6, 12, 'Itotal in Current Case (mA)');
      put(infoGrid, 6, 13, 'Efficiency in Current Case');
      put(infoGrid, 6, 14, '备注');
      put(infoGrid, 8, 14, '备注 所有得出的电源效率-xx%用于补偿');
      SC_SMPS_LOADS.forEach((load, i) => put(infoGrid, 7, 5 + i, load));
      // SMPS 区：PMIC / Type / Voltage(V) 与各负载点效率来自模板固定数据，效率占位 0.8
      smpsRowDefs.forEach((rowDef, i) => {
        const r = smpsFirst + i;
        const lib = rowDef.lib || [];
        if (lib[1]) put(infoGrid, r, 1, lib[1]);                  // A PMIC
        put(infoGrid, r, 2, rowDef.name);                          // B SMPS
        if (lib[2]) put(infoGrid, r, 3, lib[2]);                  // C Type
        if (lib[3]) put(infoGrid, r, 4, lib[3]);                  // D Voltage (V)
        SC_SMPS_LOADS.forEach((_, index) => {
          put(infoGrid, r, 5 + index, SC_SMPS_DEFAULT_EFF);
        });
      });

      put(infoGrid, ldoTitleRow, 1, '3. LDO Information');
      ['PMIC', 'LDO', 'Type', 'Voltage (V)', 'V_In（DCDC）', 'Voltage (V)', 'V_In (V)', 'V_Out (V)', 'Efficiency (%)']
        .forEach((label, i) => put(infoGrid, ldoHeadRow, i + 1, label));
      // LDO 区：PMIC / Type / Voltage(V) / V_In（DCDC）/ V_In / V_Out 同样取模板固定数据
      ldoRowDefs.forEach((rowDef, i) => {
        const r = ldoFirst + i;
        const lib = rowDef.lib || [];
        if (lib[1]) put(infoGrid, r, 1, lib[1]);                  // A PMIC
        put(infoGrid, r, 2, rowDef.name);                          // B LDO
        if (lib[2]) put(infoGrid, r, 3, lib[2]);                  // C Type
        if (lib[3]) put(infoGrid, r, 4, lib[3]);                  // D Voltage (V)
        if (lib[4]) put(infoGrid, r, 5, lib[4]);                  // E V_In（DCDC）
        if (lib[5]) put(infoGrid, r, 6, lib[5]);                  // F Voltage (V)
        if (lib[6] !== undefined && lib[6] !== '') put(infoGrid, r, 7, lib[6]);   // G V_In (V)
        if (lib[7] !== undefined && lib[7] !== '') put(infoGrid, r, 8, lib[7]);   // H V_Out (V)
      });

      const infoFormulas = [];
      smpsRowDefs.forEach((rowDef, i) => {
        const r = smpsFirst + i;
        // 该 SMPS 在实测数据里承担的电流合计（3 表 Q = DCDC 名称，O = Iavg；动态行尾）
        infoFormulas.push({
          addr: 'L' + r,
          f: `SUMIF('3_功耗采集数据表'!$Q$4:$Q$${lastDataRow},$B${r},'3_功耗采集数据表'!$O$4:$O$${lastDataRow})`,
        });
        // 在相邻两个负载点之间线性插值求当前电流下的效率（不用数组公式，WPS/旧版 Excel 也能算）
        const at = `MATCH($L${r},$E$7:$K$7,1)`;
        const eff1 = `INDEX($E${r}:$K${r},${at})`;
        const eff2 = `INDEX($E${r}:$K${r},${at}+1)`;
        const load1 = `INDEX($E$7:$K$7,${at})`;
        const load2 = `INDEX($E$7:$K$7,${at}+1)`;
        infoFormulas.push({
          addr: 'M' + r,
          f: `IFERROR(IF($L${r}<=$E$7,$E${r},IF($L${r}>=$K$7,$K${r},`
            + `${eff1}+(${eff2}-${eff1})*($L${r}-${load1})/(${load2}-${load1}))),$E${r})`,
        });
      });
      ldoRowDefs.forEach((rowDef, i) => {
        const r = ldoFirst + i;
        // LDO 效率 ≈ V_Out / V_In
        infoFormulas.push({ addr: 'I' + r, f: `IFERROR($H${r}/$G${r},1)` });
      });

      workbook.SheetNames.push('2_电源信息表');
      workbook.Sheets['2_电源信息表'] = scSheetFromAoa(infoGrid, {
        cols: [{ wch: 16 }, { wch: 14 }, { wch: 10 }, { wch: 14 }, { wch: 12 }, { wch: 12 }, { wch: 12 }, { wch: 12 }, { wch: 12 }, { wch: 12 }, { wch: 12 }, { wch: 22 }, { wch: 22 }, { wch: 30 }],
        merges: [
          { s: { r: 0, c: 0 }, e: { r: 0, c: 3 } },
          { s: { r: 4, c: 0 }, e: { r: 4, c: 12 } },
          { s: { r: 5, c: 4 }, e: { r: 5, c: 10 } },
          { s: { r: 5, c: 0 }, e: { r: 6, c: 0 } },
          { s: { r: 5, c: 1 }, e: { r: 6, c: 1 } },
          { s: { r: 5, c: 2 }, e: { r: 6, c: 2 } },
          { s: { r: 5, c: 3 }, e: { r: 6, c: 3 } },
          { s: { r: 5, c: 11 }, e: { r: 6, c: 11 } },
          { s: { r: 5, c: 12 }, e: { r: 6, c: 12 } },
        ],
      });
      applyFormulas(workbook.Sheets['2_电源信息表'], infoFormulas);
      formatRange(workbook.Sheets['2_电源信息表'], ['E', 'F', 'G', 'H', 'I', 'J', 'K'], smpsFirst, smpsLast, '0%');
      formatRange(workbook.Sheets['2_电源信息表'], ['L'], smpsFirst, smpsLast, '0.000');
      formatRange(workbook.Sheets['2_电源信息表'], ['M'], smpsFirst, smpsLast, '0%');
      formatRange(workbook.Sheets['2_电源信息表'], ['I'], ldoFirst, ldoLast, '0.00%');

      // ---------- 3_功耗采集数据表（24 列 A-X，核心公式区） ----------
      const acqAoa = [['Power Board Channel Allocation'], ACQ_HEADERS.slice(), ACQ_SUB_HEADERS.slice()];
      channels.forEach((row) => {
        const priority = scText(row, 'priority');
        const moduleCode = (scText(row, 'module').match(/^(\d+)/) || [])[1] || '';
        const defaultInclude = (priority === '必须' && moduleCode !== '00') ? 'Y' : 'N';
        acqAoa.push([
          scSheetValue(row, 'module'),
          scSheetValue(row, 'sub_module'),
          scSheetValue(row, 'tiny_module'),
          scSheetValue(row, 'power_domain'),
          scSheetValue(row, 'priority'),
          scSheetValue(row, 'net'),
          scSheetValue(row, 'net_plus'),
          scSheetValue(row, 'net_minus'),
          scSheetValue(row, 'resistor'),
          scSheetValue(row, 'resistor_ref'),
          scSheetValue(row, 'qc_channel'),
          '',                                         // L: 采样通道NI（1 表已删该列，3 表保留列位）
          '',                                         // M: 采样通道编号（QEPM）— 公式生成
          '', '', '',                                 // N/P/Q: Vavg / Iavg / Pavg — 公式取实测值
          scText(row, 'dcdc_l1') || '-',              // Q: 输入电源-1级_DCDC
          '',                                         // R: DCDC 效率 — 公式
          scText(row, 'ldo_l2') || '-',               // S: 输入电源-2级_LDO
          '',                                         // T: LDO 效率 — 公式
          '',                                         // U: Total Efficiency — 公式
          '',                                         // V: Power @VBATT mW — 公式
          defaultInclude,                             // W: Include in Sum?（仅模块非 00 且严格“必须”默认 Y）
          '',                                         // X: Power in Sum(mW) — 公式
        ]);
      });

      // 同一 QC 通道被多行共用（合并项）时，统一映射到该 QC 首次有效行的 NET-，保证 5/6 表 HLOOKUP 能命中
      const firstRowByQc = new Map();
      channels.forEach((row, index) => {
        const qc = scText(row, 'qc_channel');
        if (qc && qc !== '-' && !firstRowByQc.has(qc)) firstRowByQc.set(qc, 4 + index);
      });
      const acqFormulas = [];
      for (let r = 4; r <= lastDataRow; r++) {
        // QEPM 通道名 = QC 通道 + NET-（与 5/6 表的列名保持一致）
        const row = channels[r - 4] || {};
        const qc = scText(row, 'qc_channel');
        const firstQcRow = qc && qc !== '-' ? firstRowByQc.get(qc) : 0;
        if (firstQcRow && firstQcRow !== r) {
          acqFormulas.push({ addr: 'M' + r, t: 'str', f: `$K${r}&"_"&$H${firstQcRow}` });
        } else {
          acqFormulas.push({ addr: 'M' + r, t: 'str', f: `IF(OR($H${r}="",$H${r}="-"),$K${r},$K${r}&"_"&$H${r})` });
        }
        acqFormulas.push({ addr: 'N' + r, f: `IFERROR(HLOOKUP("*"&$M${r}&"_V",'5-测试原始数据'!$A$3:$ZZ$9,4,FALSE)/1000,0)` });
        acqFormulas.push({ addr: 'O' + r, f: `IFERROR(HLOOKUP("*"&$M${r}&"_I",'5-测试原始数据'!$A$3:$ZZ$9,4,FALSE),0)` });
        acqFormulas.push({ addr: 'P' + r, f: `IFERROR(HLOOKUP("*"&$M${r}&"_P",'5-测试原始数据'!$A$3:$ZZ$9,4,FALSE),0)` });
        acqFormulas.push({ addr: 'R' + r, f: `IF($Q${r}="-",1,IFERROR(VLOOKUP($Q${r},${smpsLookup},12,FALSE),1))` });
        acqFormulas.push({ addr: 'T' + r, f: `IF($S${r}="-",1,IFERROR(VLOOKUP($S${r},${ldoLookup},8,FALSE),1))` });
        acqFormulas.push({ addr: 'U' + r, f: `$R${r}*$T${r}` });
        acqFormulas.push({ addr: 'V' + r, f: `IFERROR($P${r}/$U${r},0)` });
        acqFormulas.push({ addr: 'X' + r, f: `IF($W${r}="Y",$V${r},0)` });
      }

      workbook.SheetNames.push('3_功耗采集数据表');
      workbook.Sheets['3_功耗采集数据表'] = scSheetFromAoa(acqAoa, {
        cols: ACQ_COL_WIDTHS,
        merges: [
          { s: { r: 0, c: 0 }, e: { r: 0, c: 23 } },
          { s: { r: 1, c: 0 }, e: { r: 2, c: 0 } },     // A 模块
          { s: { r: 1, c: 1 }, e: { r: 2, c: 1 } },     // B 子模块
          { s: { r: 1, c: 2 }, e: { r: 2, c: 2 } },     // C tiny模块
          { s: { r: 1, c: 3 }, e: { r: 2, c: 3 } },     // D power domain
          { s: { r: 1, c: 4 }, e: { r: 2, c: 4 } },     // E 优先级
          { s: { r: 1, c: 5 }, e: { r: 2, c: 5 } },     // F 采样通道
          { s: { r: 1, c: 6 }, e: { r: 2, c: 6 } },     // G NET+
          { s: { r: 1, c: 7 }, e: { r: 2, c: 7 } },     // H NET-
          { s: { r: 1, c: 8 }, e: { r: 2, c: 8 } },     // I 采样电阻
          { s: { r: 1, c: 9 }, e: { r: 2, c: 9 } },     // J 电阻编号
          { s: { r: 1, c: 10 }, e: { r: 2, c: 10 } },   // K QC
          { s: { r: 1, c: 11 }, e: { r: 2, c: 11 } },   // L NI
          { s: { r: 1, c: 12 }, e: { r: 2, c: 12 } },   // M QEPM
          { s: { r: 1, c: 13 }, e: { r: 1, c: 15 } },   // N:P 模块（Vavg / Iavg / Pavg）
          { s: { r: 1, c: 16 }, e: { r: 1, c: 17 } },   // Q:R DCDC / Efficiency
          { s: { r: 1, c: 18 }, e: { r: 1, c: 19 } },   // S:T LDO / Efficiency
          { s: { r: 1, c: 20 }, e: { r: 2, c: 20 } },   // U Total Efficiency
          { s: { r: 1, c: 21 }, e: { r: 2, c: 21 } },   // V Power @VBATT
          { s: { r: 1, c: 22 }, e: { r: 2, c: 22 } },   // W Include in Sum?
          { s: { r: 1, c: 23 }, e: { r: 2, c: 23 } },   // X Power in Sum
        ],
      });
      applyFormulas(workbook.Sheets['3_功耗采集数据表'], acqFormulas);
      formatRange(workbook.Sheets['3_功耗采集数据表'], ['N', 'O'], 4, lastDataRow, '0.00');
      formatRange(workbook.Sheets['3_功耗采集数据表'], ['R', 'T', 'U'], 4, lastDataRow, '0.00%');
      formatRange(workbook.Sheets['3_功耗采集数据表'], ['V', 'X'], 4, lastDataRow, '0.00');

      // ---------- 4-统计（按参考模板结构重写：模块占比 + 各模块子模块电池端/负载端明细） ----------
      const statGrid = [];
      const colLetter = (index) => XLSX.utils.encode_col(index);
      const quoteFormulaText = (value) => String(value == null ? '' : value).replace(/"/g, '""');
      const statModuleMeta = (raw) => {
        const clean = sanitizeChannelText(raw);
        const token = (clean.split(/\s+/)[0] || clean).trim();
        const codeMatch = token.match(/^(\d+)/);
        const code = codeMatch ? codeMatch[1] : '';
        const titlePart = code ? token.replace(new RegExp('^' + code + '[\\s_-]*'), '') : token;
        return { raw: clean, code, label: token || clean, titlePart: titlePart || token || clean };
      };
      const statGroups = [];
      const statGroupMap = new Map();
      channels.forEach((row, index) => {
        const rawModule = sanitizeChannelText(scText(row, 'module'));
        if (!rawModule) return;
        if (!statGroupMap.has(rawModule)) {
          const group = { info: statModuleMeta(rawModule), rows: [] };
          statGroupMap.set(rawModule, group);
          statGroups.push(group);
        }
        statGroupMap.get(rawModule).rows.push({
          excelRow: 4 + index,
          sub: sanitizeChannelText(scText(row, 'sub_module')),
          qc: scText(row, 'qc_channel'),
        });
      });
      const statActiveGroups = statGroups.filter((group) => group.rows.some((item) => item.qc && item.qc !== '-'));
      const statMerges = [];
      const statFormulas = [];
      const statSectionTitleRows = [];
      const statSectionSubTitleRows = [];
      const statSectionHeaderRows = [];
      const statSectionDataRows = [];
      const summaryModules = statActiveGroups;
      const errorColIndex = summaryModules.length;
      const errorColLetter = colLetter(errorColIndex);
      const moduleLetters = summaryModules.map((_, index) => colLetter(index));

      put(statGrid, 1, 1, '1. 模块占比');
      put(statGrid, 2, 1, '折算到电池端_mW@VBAT(含电源效率，电源效率存在误差)');
      put(statGrid, 6, 1, '负载端_mW@负载(无电源效率)');
      put(statGrid, 10, 1, '负载端/电池端效率_%');
      [3, 7, 11].forEach((headerRow) => {
        summaryModules.forEach((group, index) => put(statGrid, headerRow, index + 1, group.info.label));
        put(statGrid, headerRow, errorColIndex + 1, 'ERROR');
      });
      [2, 6, 10].forEach((rowNumber) => {
        statMerges.push({ s: { r: rowNumber - 1, c: 0 }, e: { r: rowNumber - 1, c: Math.max(errorColIndex, 0) } });
      });
      const findModule00TargetRow = (group) => {
        const vph = group.rows.find((item) => /VPH/i.test(item.sub));
        if (vph) return vph.excelRow;
        const valid = group.rows.find((item) => item.qc && item.qc !== '-');
        return (valid || group.rows[0]).excelRow;
      };
      summaryModules.forEach((group, index) => {
        const letter = moduleLetters[index];
        if (group.info.code === '00') {
          const targetRow = findModule00TargetRow(group);
          statFormulas.push({ addr: `${letter}4`, f: `'3_功耗采集数据表'!V${targetRow}` });
          statFormulas.push({ addr: `${letter}8`, f: `'3_功耗采集数据表'!P${targetRow}` });
          return;
        }
        const moduleCrit = group.info.code ? group.info.code + '*' : group.info.raw;
        const critExpr = `"${quoteFormulaText(moduleCrit)}"`;
        statFormulas.push({ addr: `${letter}4`, f: `SUMIFS(${rngX},${rngA},${critExpr},${rngW},"Y")` });
        statFormulas.push({ addr: `${letter}8`, f: `SUMIFS(${rngP},${rngA},${critExpr},${rngW},"Y")` });
      });
      if (summaryModules.length > 1) {
        const lastModuleLetter = moduleLetters[moduleLetters.length - 1];
        statFormulas.push({ addr: `${errorColLetter}4`, f: `${moduleLetters[0]}4-SUM(B4:${lastModuleLetter}4)` });
        statFormulas.push({ addr: `${errorColLetter}8`, f: `${moduleLetters[0]}8-SUM(B8:${lastModuleLetter}8)` });
      } else if (summaryModules.length === 1) {
        statFormulas.push({ addr: `${errorColLetter}4`, f: `0` });
        statFormulas.push({ addr: `${errorColLetter}8`, f: `0` });
      }
      moduleLetters.concat([errorColLetter]).forEach((letter) => {
        statFormulas.push({ addr: `${letter}12`, f: `IFERROR(${letter}8/${letter}4,0)` });
      });

      // 子模块占比：按参考模板，00_VBAT / 01_PMIC 仅进总览，其余模块逐块列子模块；
      // 3 表 A/B 未合并，可直接用 SUMIFS 按模块前缀 + 子模块名匹配，避免参考模板 OFFSET/MATCH 的合并单元格/旧行号错误。
      const detailGroups = statActiveGroups.filter((group) => group.info.code !== '00' && group.info.code !== '01');
      let statRow = 14;
      let statDetailNo = 2;
      let statMaxCols = Math.max(errorColIndex + 1, 1);
      detailGroups.forEach((group) => {
        const subs = [];
        const seenSubs = new Set();
        group.rows.forEach((item) => {
          if (!item.sub || item.sub === '-' || seenSubs.has(item.sub)) return;
          seenSubs.add(item.sub);
          subs.push(item.sub);
        });
        if (!subs.length) return;
        const maxCol = subs.length;
        statMaxCols = Math.max(statMaxCols, maxCol);
        const moduleCrit = group.info.code ? group.info.code + '*' : group.info.raw;
        const critExpr = `"${quoteFormulaText(moduleCrit)}"`;
        const sectionTitle = `${statDetailNo}. ${group.info.titlePart}占比`;
        statDetailNo += 1;

        put(statGrid, statRow, 1, sectionTitle);
        if (maxCol > 1) statMerges.push({ s: { r: statRow - 1, c: 0 }, e: { r: statRow - 1, c: maxCol - 1 } });
        statSectionTitleRows.push(statRow);
        statRow += 1;

        // 电池端块（Power in Sum + Include="Y"）
        put(statGrid, statRow, 1, '折算到电池端_mW@VBAT(含电源效率，电源效率存在误差)');
        if (maxCol > 1) statMerges.push({ s: { r: statRow - 1, c: 0 }, e: { r: statRow - 1, c: maxCol - 1 } });
        statSectionSubTitleRows.push(statRow);
        statRow += 1;
        const batteryCodesRow = statRow;
        subs.forEach((_, index) => put(statGrid, statRow, index + 1, `${group.info.code ? group.info.code + '_' : ''}${String(index).padStart(2, '0')}`));
        statSectionHeaderRows.push(statRow);
        statRow += 1;
        const batteryNamesRow = statRow;
        subs.forEach((sub, index) => put(statGrid, statRow, index + 1, sub));
        statSectionHeaderRows.push(statRow);
        statRow += 1;
        subs.forEach((_, index) => {
          const letter = colLetter(index);
          statFormulas.push({
            addr: `${letter}${statRow}`,
            f: `SUMIFS(${rngX},${rngA},${critExpr},${rngB},${letter}${batteryNamesRow}&"*",${rngW},"Y")`,
          });
        });
        statSectionDataRows.push(statRow);
        statRow += 2;

        // 负载端块（Pavg + Include="Y"）
        put(statGrid, statRow, 1, '负载端_mW@负载(无电源效率)');
        if (maxCol > 1) statMerges.push({ s: { r: statRow - 1, c: 0 }, e: { r: statRow - 1, c: maxCol - 1 } });
        statSectionSubTitleRows.push(statRow);
        statRow += 1;
        const loadCodesRow = statRow;
        subs.forEach((_, index) => put(statGrid, statRow, index + 1, `${group.info.code ? group.info.code + '_' : ''}${String(index).padStart(2, '0')}`));
        statSectionHeaderRows.push(statRow);
        statRow += 1;
        const loadNamesRow = statRow;
        subs.forEach((sub, index) => put(statGrid, statRow, index + 1, sub));
        statSectionHeaderRows.push(statRow);
        statRow += 1;
        subs.forEach((_, index) => {
          const letter = colLetter(index);
          statFormulas.push({
            addr: `${letter}${statRow}`,
            f: `SUMIFS(${rngP},${rngA},${critExpr},${rngB},${letter}${loadNamesRow}&"*",${rngW},"Y")`,
          });
        });
        statSectionDataRows.push(statRow);
        statRow += 2;
      });

      workbook.SheetNames.push('4-统计');
      workbook.Sheets['4-统计'] = scSheetFromAoa(statGrid, {
        cols: Array.from({ length: statMaxCols }, (_, index) => ({ wch: index === 0 ? 15 : 14 })),
        merges: statMerges,
      });
      applyFormulas(workbook.Sheets['4-统计'], statFormulas);
      formatRange(workbook.Sheets['4-统计'], moduleLetters.concat([errorColLetter]), 4, 4, '0.00');
      formatRange(workbook.Sheets['4-统计'], moduleLetters.concat([errorColLetter]), 8, 8, '0.00');
      formatRange(workbook.Sheets['4-统计'], moduleLetters.concat([errorColLetter]), 12, 12, '0.0%');
      statSectionDataRows.forEach((r) => {
        formatRange(workbook.Sheets['4-统计'], Array.from({ length: statMaxCols }, (_, index) => colLetter(index)), r, r, '0.00');
      });

      // ---------- 5-测试原始数据 / 6-QEPM原始数据 ----------
      // 5 表完全镜像 6 表（第 1 行元数据、第 3 行表头、第 4 行 EPM 映射），第 6 行给各列均值；
      // 3_ 表的 HLOOKUP(...,$A$3:$ZZ$9,4) 取的就是 5 表第 6 行。5/6 列数必须严格一致。
      const totalRawCols = 1 + channelNames.length * 3 + 1; // Time Offset + 3*通道 + System Messages
      const testRawAoa = buildQepmSheetAoa(channelNames);
      testRawAoa.push([]);
      testRawAoa.push(new Array(totalRawCols).fill(''));
      const testRawFormulas = [];
      for (let c = 1; c <= Math.min(11, totalRawCols); c++) {
        const letter = XLSX.utils.encode_col(c - 1);
        testRawFormulas.push({ addr: `${letter}1`, f: `'6-QEPM原始数据'!${letter}1` });
      }
      for (let c = 1; c <= totalRawCols; c++) {
        const letter = XLSX.utils.encode_col(c - 1);
        testRawFormulas.push({ addr: `${letter}3`, f: `'6-QEPM原始数据'!${letter}3` });
        testRawFormulas.push({ addr: `${letter}4`, f: `'6-QEPM原始数据'!${letter}4` });
      }
      for (let c = 2; c <= totalRawCols; c++) {
        const letter = XLSX.utils.encode_col(c - 1);
        // 空列 AVERAGE 会返回 #DIV/0!，直接传给 3 表 HLOOKUP 会变成 #DIV/0!，故用 IFERROR 归 0
        testRawFormulas.push({
          addr: `${letter}6`,
          f: `IFERROR(AVERAGE('6-QEPM原始数据'!${letter}5:${letter}100000),0)`,
        });
      }
      const rawCols = [{ wch: 12 }]
        .concat(channelNames.flatMap(() => [{ wch: 14 }, { wch: 14 }, { wch: 12 }]))
        .concat([{ wch: 16 }]);
      workbook.SheetNames.push('5-测试原始数据');
      workbook.Sheets['5-测试原始数据'] = scSheetFromAoa(testRawAoa, { cols: rawCols });
      applyFormulas(workbook.Sheets['5-测试原始数据'], testRawFormulas);

      workbook.SheetNames.push('6-QEPM原始数据');
      workbook.Sheets['6-QEPM原始数据'] = scSheetFromAoa(buildQepmSheetAoa(channelNames), { cols: rawCols });

      // ---------- 附录-DOU测试场景（参考模板为空表，预留记录区） ----------
      workbook.SheetNames.push('附录-DOU测试场景');
      workbook.Sheets['附录-DOU测试场景'] = XLSX.utils.aoa_to_sheet([]);

      // ---------- 统一套用样式：合并单元格 / 表头配色 / 优先级条件色 / 列宽 / 冻结窗格 ----------
      // 分组交替色：同一模块内的通道保持同色，换模块换色（原模板按板卡/模块分组交替取样）
      const groupParity = new Map();
      let parity = 0;
      let lastModuleName = null;
      channels.forEach((row, index) => {
        const moduleName = scText(row, 'module');
        if (moduleName && lastModuleName !== null && moduleName !== lastModuleName) parity = 1 - parity;
        if (moduleName) lastModuleName = moduleName;
        groupParity.set(3 + index, parity);   // 1_电源配置表 数据行
        groupParity.set(4 + index, parity);   // 3_功耗采集数据表 数据行
      });
      const priorityFillOf = (row) => SC_PRIORITY_FILL[scText(row, 'priority')] || SC_COLOR.white;

      // --- 0-封面 ---
      const coverSheet = workbook.Sheets['0-封面'];
      styleRange(coverSheet, 7, 1, 9, 1, scStyle({ fill: SC_COLOR.headerBlue, bold: true, h: 'left' }));

      // --- 1_电源配置表：A-O 15 列，表头浅蓝，A/B/C 青绿，D 浅黄，K 采样通道按分组交替 ---
      const configSheet = workbook.Sheets['1_电源配置表'];
      const configLastRow = 2 + channels.length;
      configSheet['!cols'] = [{ wch: 14 }, { wch: 14 }, { wch: 16 }, { wch: 22 }, { wch: 10 },
        { wch: 22 }, { wch: 24 }, { wch: 24 }, { wch: 10 }, { wch: 12 },
        { wch: 16 }, { wch: 18 }, { wch: 18 }, { wch: 30 }, { wch: 18 }];
      styleRange(configSheet, 1, 1, 1, 15, scStyle({ fill: SC_COLOR.headerBlue, bold: true, h: 'left', wrap: true }));
      styleRange(configSheet, 2, 1, 2, 15, scStyle({ fill: SC_COLOR.headerBlue, bold: true, wrap: true }));
      channels.forEach((row, index) => {
        const r = 3 + index;
        styleRange(configSheet, r, 1, r, 3, scStyle({ fill: SC_COLOR.teal, wrap: true }));
        styleRange(configSheet, r, 4, r, 4, scStyle({ fill: SC_COLOR.yellow }));
        styleCell(configSheet, r, 5, scStyle({ fill: priorityFillOf(row), bold: scText(row, 'priority') === '必须' }));
        styleRange(configSheet, r, 6, r, 10, scStyle({ fill: SC_COLOR.white }));
        styleCell(configSheet, r, 11, scStyle({
          fill: groupParity.get(r) ? SC_COLOR.channelAlt : SC_COLOR.channelA,
          color: SC_COLOR.fontDark,
        }));
        styleRange(configSheet, r, 12, r, 15, scStyle({ fill: SC_COLOR.white }));
        setRowHeight(configSheet, r, 22);
      });
      setRowHeight(configSheet, 1, 42);
      setRowHeight(configSheet, 2, 42);
      configSheet['!freeze'] = 'E3';
      mergeRepeatedRows(configSheet, 3, configLastRow, 1, [1]);
      mergeRepeatedRows(configSheet, 3, configLastRow, 2, [1, 2]);
      mergeRepeatedRows(configSheet, 3, configLastRow, 3, [1, 2, 3]);

      // --- 2_电源信息表：黄=待填、绿=公式、灰=表头、红=SMPS 小节标题 ---
      const infoSheet = workbook.Sheets['2_电源信息表'];
      if (infoSheet) {
        infoSheet['!cols'] = [{ wch: 18 }, { wch: 16 }, { wch: 12 }, { wch: 14 }, { wch: 12 }, { wch: 12 }, { wch: 12 },
          { wch: 12 }, { wch: 12 }, { wch: 12 }, { wch: 12 }, { wch: 22 }, { wch: 20 }, { wch: 26 }];
        styleRange(infoSheet, 1, 1, 1, 4, scStyle({ bold: true, h: 'left' }));
        styleRange(infoSheet, 2, 1, 2, 4, scStyle({ fill: SC_COLOR.gray, bold: true, wrap: true }));
        styleRange(infoSheet, 3, 1, 3, 4, scStyle({ fill: SC_COLOR.yellow }));
        styleRange(infoSheet, 5, 1, 5, 13, scStyle({ fill: SC_COLOR.red, bold: true, color: 'FFFFFFFF' }));
        styleRange(infoSheet, 6, 1, 7, 13, scStyle({ fill: SC_COLOR.gray, bold: true, wrap: true }));
        styleRange(infoSheet, smpsFirst, 1, smpsLast, 4, scStyle({ fill: SC_COLOR.yellow }));
        styleRange(infoSheet, smpsFirst, 5, smpsLast, 11, scStyle({ fill: SC_COLOR.yellow }));
        styleRange(infoSheet, smpsFirst, 12, smpsLast, 13, scStyle({ fill: SC_COLOR.green }));
        styleRange(infoSheet, ldoTitleRow, 1, ldoTitleRow, 9, scStyle({ fill: SC_COLOR.gray, bold: true, h: 'left' }));
        styleRange(infoSheet, ldoHeadRow, 1, ldoHeadRow, 9, scStyle({ fill: SC_COLOR.gray, bold: true, wrap: true }));
        styleRange(infoSheet, ldoFirst, 1, ldoLast, 4, scStyle({ fill: SC_COLOR.yellow }));
        styleRange(infoSheet, ldoFirst, 5, ldoLast, 7, scStyle({ fill: SC_COLOR.orange }));
        styleRange(infoSheet, ldoFirst, 8, ldoLast, 8, scStyle({ fill: SC_COLOR.yellow }));
        styleRange(infoSheet, ldoFirst, 9, ldoLast, 9, scStyle({ fill: SC_COLOR.green }));
        setRowHeight(infoSheet, 5, 24);
        setRowHeight(infoSheet, 6, 30);
        setRowHeight(infoSheet, ldoTitleRow, 24);
        setRowHeight(infoSheet, ldoHeadRow, 30);
        const infoMerges = infoSheet['!merges'] || (infoSheet['!merges'] = []);
        infoMerges.push({ s: { r: ldoTitleRow - 1, c: 0 }, e: { r: ldoTitleRow - 1, c: 8 } });
      }

      // --- 3_功耗采集数据表：A-X 24 列，灰表头 + 青绿模块区 + 黄色采集区 + 绿色效率列 ---
      const acqSheet = workbook.Sheets['3_功耗采集数据表'];
      acqSheet['!cols'] = ACQ_COL_WIDTHS;
      styleRange(acqSheet, 1, 1, 1, 24, scStyle({ fill: SC_COLOR.headerGray, bold: true }));
      styleRange(acqSheet, 2, 1, 3, 24, scStyle({ fill: SC_COLOR.headerGray, bold: true, wrap: true }));
      channels.forEach((row, index) => {
        const r = 4 + index;
        const alt = groupParity.get(r);
        styleRange(acqSheet, r, 1, r, 3, scStyle({ fill: SC_COLOR.teal, wrap: true }));
        styleRange(acqSheet, r, 4, r, 4, scStyle({ fill: SC_COLOR.white }));
        styleCell(acqSheet, r, 5, scStyle({ fill: priorityFillOf(row), bold: scText(row, 'priority') === '必须' }));
        styleRange(acqSheet, r, 6, r, 10, scStyle({ fill: SC_COLOR.white, name: 'Times New Roman' }));
        styleCell(acqSheet, r, 11, scStyle({ fill: alt ? SC_COLOR.channelAlt : SC_COLOR.channelA, color: SC_COLOR.fontDark }));
        styleCell(acqSheet, r, 12, scStyle({ fill: alt ? SC_COLOR.channelAlt : SC_COLOR.channelB, color: SC_COLOR.fontDark }));
        styleCell(acqSheet, r, 13, scStyle({ fill: SC_COLOR.white, name: 'Times New Roman' }));
        styleRange(acqSheet, r, 14, r, 16, scStyle({ fill: SC_COLOR.yellow, name: 'Times New Roman' }));
        styleCell(acqSheet, r, 17, scStyle({ fill: SC_COLOR.white }));
        styleCell(acqSheet, r, 18, scStyle({ fill: SC_COLOR.green, name: 'Times New Roman' }));
        styleCell(acqSheet, r, 19, scStyle({ fill: SC_COLOR.white }));
        styleCell(acqSheet, r, 20, scStyle({ fill: SC_COLOR.green, name: 'Times New Roman' }));
        styleCell(acqSheet, r, 21, scStyle({ fill: SC_COLOR.green, name: 'Times New Roman' }));
        styleCell(acqSheet, r, 22, scStyle({ fill: SC_COLOR.green, name: 'Times New Roman' }));
        styleCell(acqSheet, r, 23, scStyle({ fill: SC_COLOR.white }));
        styleCell(acqSheet, r, 24, scStyle({ fill: SC_COLOR.green, name: 'Times New Roman' }));
        setRowHeight(acqSheet, r, 25);
      });
      setRowHeight(acqSheet, 1, 26.4);
      setRowHeight(acqSheet, 2, 34);
      setRowHeight(acqSheet, 3, 22);
      acqSheet['!freeze'] = 'N4';
      // 注意：3 表的 A/B 列不做纵向合并——4-统计 的 SUMIFS 要按「模块+子模块」逐行匹配；
      // 合并后非块首行的值为空会统计不到；1-表（无公式）做显示型合并。

      // --- 4-统计：小节标题浅蓝、表头与数据浅绿 ---
      const statSheet = workbook.Sheets['4-统计'];
      const statLastCol = Math.max(statMaxCols, 1);
      styleRange(statSheet, 1, 1, 1, statLastCol, scStyle({ bold: true, h: 'left', border: false }));
      [2, 6, 10].forEach((r) => {
        styleRange(statSheet, r, 1, r, statLastCol, scStyle({ fill: SC_COLOR.sectionBlue, bold: true, h: 'left' }));
        setRowHeight(statSheet, r, 24);
      });
      [3, 7, 11].forEach((r) => {
        styleRange(statSheet, r, 1, r, statLastCol, scStyle({ fill: SC_COLOR.green, bold: true, wrap: true }));
        setRowHeight(statSheet, r, 24);
      });
      [4, 8, 12].forEach((r) => styleRange(statSheet, r, 1, r, statLastCol, scStyle({ fill: SC_COLOR.green })));
      statSectionTitleRows.forEach((r) => {
        styleRange(statSheet, r, 1, r, statLastCol, scStyle({ fill: SC_COLOR.sectionBlue, bold: true, h: 'left' }));
        setRowHeight(statSheet, r, 24);
      });
      statSectionSubTitleRows.forEach((r) => {
        styleRange(statSheet, r, 1, r, statLastCol, scStyle({ fill: SC_COLOR.sectionBlue, bold: true, h: 'left' }));
        setRowHeight(statSheet, r, 22);
      });
      statSectionHeaderRows.forEach((r) => {
        styleRange(statSheet, r, 1, r, statLastCol, scStyle({ fill: SC_COLOR.green, bold: true, wrap: true }));
      });
      statSectionDataRows.forEach((r) => {
        styleRange(statSheet, r, 1, r, statLastCol, scStyle({ fill: SC_COLOR.green }));
      });

      // --- 5-测试原始数据 / 6-QEPM原始数据：表头灰底、EPM 行浅黄、均值行浅绿 ---
      const testSheet = workbook.Sheets['5-测试原始数据'];
      if (testSheet) {
        styleRange(testSheet, 1, 1, 1, Math.min(11, totalRawCols), scStyle({ fill: SC_COLOR.green, bold: true, border: false, h: 'left' }));
        styleRange(testSheet, 3, 1, 3, totalRawCols, scStyle({ fill: SC_COLOR.headerGray, bold: true, border: false }));
        styleRange(testSheet, 4, 1, 4, totalRawCols, scStyle({ fill: SC_COLOR.yellow, border: false }));
        styleRange(testSheet, 6, 1, 6, totalRawCols, scStyle({ fill: SC_COLOR.green, bold: true, border: false }));
        setRowHeight(testSheet, 3, 24);
      }
      const qepmSheet = workbook.Sheets['6-QEPM原始数据'];
      if (qepmSheet) {
        styleRange(qepmSheet, 1, 1, 1, Math.min(11, totalRawCols), scStyle({ fill: SC_COLOR.green, bold: true, border: false, h: 'left' }));
        styleRange(qepmSheet, 3, 1, 3, totalRawCols, scStyle({ fill: SC_COLOR.headerGray, bold: true, border: false }));
        styleRange(qepmSheet, 4, 1, 4, totalRawCols, scStyle({ fill: SC_COLOR.yellow, border: false }));
      }

      return workbook;
    }

    function updateAutoGenAvailability() {
      const button = document.getElementById('autoGenBtn');
      const label = document.getElementById('autoGenBtnLabel');
      const hint = document.getElementById('autoGenHint');
      const badge = document.getElementById('autoGenBadge');
      if (!button) return;

      const validCount = state.samplingChannelOnlineRows
        .filter((row) => Object.keys(row).some((key) => scText(row, key) !== '')).length;

      button.disabled = validCount === 0;
      button.classList.toggle('is-ready', validCount > 0);
      if (label) label.textContent = validCount > 0 ? '生成拆解模板（' + validCount + ' 个通道）' : '生成拆解模板';
      if (hint) {
        hint.classList.toggle('is-ready', validCount > 0);
        hint.innerHTML = validCount > 0
          ? '<span class="material-symbols-outlined">task_alt</span>已就绪：将写入 ' + validCount + ' 条通道到 1_电源配置表 与 3_功耗采集数据表'
          : '<span class="material-symbols-outlined">error</span>请先填写采样通道';
      }
      if (badge) badge.textContent = validCount === 0 ? '待生成' : (autoGenDone ? '已生成' : '可生成');

      // 配置文件生成同样依赖这批复用的通道数据，跟着一起刷新可用态
      if (typeof updateConfigGenAvailability === 'function') updateConfigGenAvailability();
    }

    // v70：生成模板后不再自动下载，改为在下方渲染「生成结果文件卡片」，由用户点「下载 XLSX」
    // 交互与「配置文件生成」保持一致（同样复用 .config-file-* 卡片样式）
    let autoGenFile = null;
    let autoGenError = '';
    // v74：最近一次「保存到项目模板管理」的结果，用于在卡片上显示已保存状态
    let autoGenSaved = null;

    function autoGenTimeText(ts) {
      const d = new Date(ts || Date.now());
      const pad = (x) => String(x).padStart(2, '0');
      return pad(d.getMonth() + 1) + '-' + pad(d.getDate()) + ' ' + pad(d.getHours()) + ':' + pad(d.getMinutes()) + ':' + pad(d.getSeconds());
    }

    function renderAutoGen() {
      const box = document.getElementById('autoGenResult');
      if (!box) return;
      const parts = [];
      if (autoGenError) {
        parts.push('<div class="config-gen-error"><span class="material-symbols-outlined">error</span>'
          + escapeHtml(autoGenError) + '</div>');
      }
      if (autoGenFile) {
        const validCount = state.samplingChannelOnlineRows
          .filter((row) => Object.keys(row).some((key) => scText(row, key) !== '')).length;
        const stale = validCount !== autoGenFile.channelCount;
        parts.push('<div class="config-gen-summary">'
          + '<span class="config-gen-stat"><b>1</b> 个模板文件</span>'
          + '<span class="config-gen-stat"><b>' + autoGenFile.channelCount + '</b> 条通道</span>'
          + '<span class="config-gen-stat"><b>' + BREAKDOWN_SHEET_NAMES.length + '</b> 个 Sheet</span>'
          + (autoGenFile.sizeText ? '<span class="config-gen-stat">' + escapeHtml(autoGenFile.sizeText) + '</span>' : '')
          + (stale ? '<span class="config-gen-stat is-warn"><b>通道已变化</b> 建议重新生成</span>' : '')
          + '</div>');
        parts.push('<div class="config-file-list">'
          + '<article class="config-file-card">'
          + '<div class="config-file-head">'
          + '<span class="config-file-icon"><span class="material-symbols-outlined">table_view</span></span>'
          + '<div class="config-file-title">'
          + '<strong>' + escapeHtml(autoGenFile.fileName) + '</strong>'
          + '<small>' + escapeHtml(autoGenFile.detail) + ' · 生成于 ' + escapeHtml(autoGenTimeText(autoGenFile.at)) + '</small>'
          + '</div></div>'
          + '<div class="config-file-actions">'
          + '<button type="button" class="config-file-download" data-auto-gen-action="download">'
          + '<span class="material-symbols-outlined">download</span>下载 XLSX</button>'
          + renderAutoGenSaveButton()
          + '</div></article></div>');
        if (autoGenSaved) {
          parts.push('<p class="auto-gen-saved-hint"><span class="material-symbols-outlined">task_alt</span>'
            + '<span>已保存到「项目模板管理」：' + escapeHtml(autoGenSaved.name)
            + ' · v' + escapeHtml(String(autoGenSaved.version))
            + '（' + escapeHtml(autoGenTimeText(autoGenSaved.at)) + '）</span></p>');
        }
        parts.push('<p class="auto-gen-download-hint"><span class="material-symbols-outlined">info</span>'
          + '<span>文件已生成但<b>不会自动下载</b>，确认无误后点「下载 XLSX」保存到本地；页面刷新后需重新生成。</span></p>');
      }
      if (!parts.length) {
        box.classList.add('hidden');
        box.innerHTML = '';
        return;
      }
      box.classList.remove('hidden');
      box.innerHTML = parts.join('');
    }

    // v74：把生成好的 xlsx 直接存入「项目模板管理」，不用先下载再上传。
    // 每次保存都新增一条记录；继续编辑后保存则版本号 +1（历史版本保留）。
    function renderAutoGenSaveButton() {
      if (!autoGenFile || !autoGenFile.blob) return '';
      const isAdmin = Boolean(window.powerAuth && window.powerAuth.isAdmin && window.powerAuth.isAdmin());
      if (!isAdmin) {
        return '<button type="button" class="config-file-save" disabled title="仅管理员邮箱账号可保存到项目模板管理">'
          + '<span class="material-symbols-outlined">cloud_upload</span>仅管理员可保存</button>';
      }
      if (autoGenSaved) {
        return '<button type="button" class="config-file-save is-saved" disabled>'
          + '<span class="material-symbols-outlined">task_alt</span>已保存 v' + escapeHtml(String(autoGenSaved.version)) + '</button>';
      }
      return '<button type="button" class="config-file-save" data-auto-gen-action="save">'
        + '<span class="material-symbols-outlined">cloud_upload</span>保存到项目模板管理</button>';
    }

    async function saveAutoGenToLibrary() {
      if (!autoGenFile || !autoGenFile.blob) return;
      if (!(window.powerAuth && window.powerAuth.isAdmin && window.powerAuth.isAdmin())) {
        alert('只有管理员邮箱账号可以保存到项目模板管理。');
        return;
      }
      const nameInput = document.getElementById('autoGenProjectName');
      const name = String((nameInput && nameInput.value) || '').trim() || builderProjectName;
      if (!name) {
        setAutoGenNameInvalid(true);
        if (nameInput) nameInput.focus({ preventScroll: true });
        return;
      }
      const version = nextBuilderSaveVersion();
      const trigger = document.querySelector('#autoGenResult [data-auto-gen-action="save"]');
      if (trigger) {
        trigger.disabled = true;
        trigger.innerHTML = '<span class="material-symbols-outlined animate-spin">progress_activity</span>正在保存…';
      }
      try {
        const file = new File([autoGenFile.blob], autoGenFile.fileName, {
          type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        });
        const projectId = activeBuilderProjectId();
        const record = await saveTemplate(file, name, {
          version: version,
          kind: TEMPLATE_KIND_DISASSEMBLY,
          projectId: projectId,
        });
        const savedVersion = Number(record.version) || version;
        // 源数据（通道行 + 生成参数）按模板 ID 落本地，供「继续编辑」还原
        putBuilderSource(record.id, {
          name: name,
          version: savedVersion,
          artifact: TEMPLATE_KIND_DISASSEMBLY,
          projectId: projectId,
          rootId: builderEditing && builderEditing.rootId ? builderEditing.rootId : record.id,
          channels: state.samplingChannelOnlineRows.map((row) => Object.assign({}, row)),
          config: typeof collectConfigGenOptions === 'function' ? collectConfigGenOptions() : {},
          savedAt: Date.now(),
        });
        builderEditing = {
          templateId: record.id,
          version: savedVersion,
          rootId: builderEditing && builderEditing.rootId ? builderEditing.rootId : record.id,
          name: name,
        };
        autoGenSaved = { id: record.id, name: name, version: savedVersion, at: Date.now() };
        snapshotActiveBuilderProject();
        renderAutoGenEditHint();
        renderAutoGen();
        await refreshTemplateList();
      } catch (error) {
        console.error(error);
        autoGenError = '保存到项目模板管理失败：' + (error && error.message ? error.message : '未知错误');
        renderAutoGen();
      }
    }

    function downloadAutoGenFile() {
      if (!autoGenFile || !autoGenFile.url) return;
      const link = document.createElement('a');
      link.href = autoGenFile.url;
      link.download = autoGenFile.fileName;
      link.rel = 'noopener';
      document.body.appendChild(link);
      link.click();
      link.remove();
    }

    function setAutoGenFile(result) {
      // 旧文件对象不再使用，先释放，避免内存里堆积多份 xlsx
      if (autoGenFile && autoGenFile.url) {
        try { URL.revokeObjectURL(autoGenFile.url); } catch { /* ignore */ }
      }
      autoGenFile = result;
      autoGenDone = true;
      autoGenError = '';
      autoGenSaved = null;
      renderAutoGen();
    }

    function showAutoGenError(message) {
      autoGenError = message || '未知错误';
      renderAutoGen();
    }

    // v72：项目名称必填的错误态（红框 + 提示），输入即清除
    function setAutoGenNameInvalid(invalid) {
      const input = document.getElementById('autoGenProjectName');
      const error = document.getElementById('autoGenProjectError');
      if (input) input.classList.toggle('is-invalid', !!invalid);
      if (error) error.classList.toggle('hidden', !invalid);
    }

    async function handleAutoGenClick() {
      const rows = state.samplingChannelOnlineRows
        .filter((row) => Object.keys(row).some((key) => scText(row, key) !== ''));
      if (!rows.length) {
        alert('请先填写采样通道');
        return;
      }
      if (typeof XLSX === 'undefined' || !XLSX.utils) {
        alert('Excel 生成库（SheetJS）未加载，请检查网络后刷新页面重试');
        return;
      }
      const button = document.getElementById('autoGenBtn');
      const projectNameInput = document.getElementById('autoGenProjectName');
      const projectName = String((projectNameInput && projectNameInput.value) || '').trim();
      // v72：项目名称必填（由新建项目弹窗默认带入），留空直接拦下并高亮，不再回退「新项目」
      if (!projectName) {
        setAutoGenNameInvalid(true);
        if (projectNameInput) projectNameInput.focus({ preventScroll: true });
        return;
      }
      setAutoGenNameInvalid(false);
      const originalLabel = button ? button.innerHTML : '';
      if (button) {
        button.disabled = true;
        button.innerHTML = '<span class="material-symbols-outlined animate-spin">progress_activity</span> 正在生成…';
      }
      try {
        const workbook = buildBreakdownWorkbook(rows, projectName);
        const fileName = scFileName(projectName);
        // SheetJS 社区版写不出样式，统一走 ExcelJS 还原模板的合并/配色/列宽/冻结
        const writeResult = await scBuildWorkbookBlob(workbook);
        try { localStorage.setItem(AUTO_GEN_PROJECT_KEY, projectName); } catch { /* ignore */ }
        const sizeKb = writeResult && writeResult.size ? Math.max(1, Math.round(writeResult.size / 1024)) + ' KB' : '';
        const styleText = writeResult && writeResult.styled
          ? '已还原模板格式（合并单元格 / 配色 / 列宽 / 冻结窗格）'
          : '样式未写入（ExcelJS 未加载，仅内容可用）';
        setAutoGenFile({
          fileName: fileName,
          channelCount: rows.length,
          sizeText: sizeKb,
          detail: rows.length + ' 条通道 · ' + BREAKDOWN_SHEET_NAMES.length + ' 个 Sheet · 统计与效率公式已写入 · ' + styleText,
          blob: writeResult && writeResult.blob ? writeResult.blob : null,
          url: writeResult && writeResult.blob ? URL.createObjectURL(writeResult.blob) : '',
          styled: !!(writeResult && writeResult.styled),
          at: Date.now(),
        });
      } catch (error) {
        console.error(error);
        // 与「配置文件生成」一致：错误就地展示，不弹窗打断
        showAutoGenError(error && error.message ? error.message : '未知错误');
      } finally {
        if (button) {
          button.innerHTML = originalLabel;
          button.disabled = false;
          updateAutoGenAvailability();
        }
      }
    }

    // Restore last used project name + wire up the generate button.
    (function initAutoGenPanel() {
      const projectNameInput = document.getElementById('autoGenProjectName');
      if (projectNameInput) {
        try {
          const saved = localStorage.getItem(AUTO_GEN_PROJECT_KEY);
          if (saved) projectNameInput.value = saved;
        } catch { /* ignore */ }
      }
      const button = document.getElementById('autoGenBtn');
      if (button) button.addEventListener('click', handleAutoGenClick);
      if (projectNameInput) {
        projectNameInput.addEventListener('input', () => setAutoGenNameInvalid(false));
      }
      // 新建项目：名称默认带入，并清掉上一个项目留下的生成结果
      // v74：继续编辑 → 名称回填，旧生成结果作废（数据变了需重新生成再保存）
      window.addEventListener('builder-project-load', (event) => {
        const name = String((event.detail && event.detail.name) || '');
        autoGenDone = false;
        autoGenError = '';
        autoGenSaved = null;
        if (autoGenFile && autoGenFile.url) {
          try { URL.revokeObjectURL(autoGenFile.url); } catch { /* ignore */ }
        }
        autoGenFile = null;
        if (projectNameInput) projectNameInput.value = name;
        setAutoGenNameInvalid(false);
        renderAutoGenEditHint();
        renderAutoGen();
        updateAutoGenAvailability();
      });
      window.addEventListener('builder-project-change', (event) => {
        const name = String((event.detail && event.detail.name) || '');
        autoGenDone = false;
        autoGenError = '';
        autoGenSaved = null;
        if (autoGenFile && autoGenFile.url) {
          try { URL.revokeObjectURL(autoGenFile.url); } catch { /* ignore */ }
        }
        autoGenFile = null;
        if (projectNameInput) projectNameInput.value = name;
        setAutoGenNameInvalid(false);
        renderAutoGen();
        updateAutoGenAvailability();
        try { localStorage.setItem(AUTO_GEN_PROJECT_KEY, name); } catch { /* ignore */ }
      });
      // 生成结果卡片上的「下载 XLSX」由用户主动点击才下载
      const resultBox = document.getElementById('autoGenResult');
      if (resultBox) {
        resultBox.addEventListener('click', (event) => {
          const trigger = event.target.closest('[data-auto-gen-action]');
          if (!trigger) return;
          if (trigger.dataset.autoGenAction === 'download') downloadAutoGenFile();
          else if (trigger.dataset.autoGenAction === 'save') saveAutoGenToLibrary();
        });
      }
      updateAutoGenAvailability();
    })();

    // ================================================================
    // 配置文件生成 —— 采样通道梳理 -> SPMv4 采样配置（.conf）
    // ================================================================
    // 与下发参考配置（DoraG_SPM1_J3501.conf / DoraG_SPM2_J3502.conf）保持同一套结构：
    //   · 每个芯片固定 48 组模拟通道（CH00~CH47），每组一条 I + 一条 V，共 96 条
    //   · 槽位：bank = nn % 4，slot = ⌊nn / 4⌋，channel = 32 * bank + 2 * slot（I 占 slot，V 占 slot + 1）
    //   · 名字：{SPM}_CH{nn}_{采样通道 NET-}，I 通道追加 _I、V 通道追加 _V
    //   · 未被占用的通道补 disabled 占位（category: NULL），保证 48 组齐全
    //   · 固定追加 16 组测试通道（SPM_SENSE48~63）与 3 个 marker，合计 131 条记录 / 芯片
    //   · 「采样通道NI」列不参与生成，只认「采样通道QC」列
    const CONFIG_GEN_OPTIONS_KEY = 'qepm_config_gen_options_v1';
    const CONFIG_GEN_ANALOG_CHANNELS = 48;
    const CONFIG_GEN_PACKAGE_DESC = 'QEPM target configuration file package';
    // 模块两位编码 -> 参考配置里的 category（00_VBAT -> 00_VBATT 等）
    const CONFIG_GEN_CATEGORY_BY_CODE = {
      '00': '00_VBATT',
      '01': '01_PMIC',
      '02': '02_AR1',
      '03': '03_MEMORY',
      '04': '04_WIFI',
      '05': '05_CAMERA',
      '06': '06_BES2800',
      '07': '07_FLASH',
      '08': '08_AUDIO',
      '09': '09_SENSOR',
      '10': '10_OTHERS',
    };
    // 每个 bank 的首个测试通道带预期电流描述与 200Ω 采样电阻；其余测试通道 1000Ω
    const CONFIG_GEN_TEST_CURRENTS = ['1.001', '10.116', '4.953', '0.502'];
    const CONFIG_GEN_MARKERS = ['PSOC_SPM_MARKER1', 'PSOC_SPM_MARKER2', 'PSOC_APQ_MSM_XO_EN'];
    // DAB 为固定值，用户不可编辑；生成与持久化统一使用该常量（全小写）
    const CONFIG_GEN_DAB_FIXED = 'spmv4';
    // 生成前必填的静态项；采集卡位号是按识别到的 SPM 芯片动态渲染的，单独校验。
    // DAB 固定 spmv4 无需用户填写，不纳入必填校验。
    const CONFIG_GEN_REQUIRED_FIELDS = [
      { id: 'configGenProject', label: '项目名称' },
      { id: 'configGenPlatform', label: '平台 / Target' },
    ];
    // 用 var 声明：bindEvents 里更早的初始化会在本段赋值前调用可用态刷新，需要拿到 undefined 而不是抛 TDZ
    var configGenState = { busy: false, files: [], packageJson: '', meta: null };
    // v75：最近一次保存到项目模板管理的结果
    var configGenSaved = null;
    // 卡位号映射的当前值 { SPM1: 'J5800', SPM2: 'J5801' }，与动态输入框双向同步
    var configGenSerials = {};
    // 当前已渲染卡位号输入框的芯片列表（顺序即生成顺序）
    var configGenRenderedChips = [];
    // 旧版本单个「采集卡位号（起始）」缓存，用于首次渲染时按芯片顺序自动递增迁移
    var configGenLegacySerial = '';

    function configGenFieldValue(id) {
      const el = document.getElementById(id);
      return el ? String(el.value == null ? '' : el.value).trim() : '';
    }

    // 读取当前动态渲染的卡位号输入框
    function configGenSerialInputs() {
      const root = document.getElementById('configGenSerialFields');
      return root ? Array.from(root.querySelectorAll('.config-gen-serial-input')) : [];
    }

    // 生成参数校验：静态两项（项目名称、平台 / Target）+ 每个已识别 SPM 芯片的卡位号；空项标红 + 汇总提示，返回第一个待填写输入框用于聚焦
    function validateConfigGenParams() {
      const missing = [];
      let firstInput = null;
      CONFIG_GEN_REQUIRED_FIELDS.forEach((field) => {
        const input = document.getElementById(field.id);
        if (!input) return;
        const empty = !String(input.value == null ? '' : input.value).trim();
        const wrap = input.closest ? input.closest('.config-gen-field') : null;
        if (wrap) wrap.classList.toggle('is-invalid', empty);
        if (empty) {
          missing.push(field.label);
          if (!firstInput) firstInput = input;
        }
      });
      configGenSerialInputs().forEach((input) => {
        const chip = input.dataset.chip || 'SPM';
        const empty = !String(input.value == null ? '' : input.value).trim();
        const wrap = input.closest ? input.closest('.config-gen-field') : null;
        if (wrap) wrap.classList.toggle('is-invalid', empty);
        if (empty) {
          missing.push(chip + ' 卡位号');
          if (!firstInput) firstInput = input;
        }
      });
      return { ok: missing.length === 0, missing: missing, firstInput: firstInput };
    }

    function showConfigGenParamError(missing) {
      const box = document.getElementById('configGenParamError');
      if (!box) return;
      box.textContent = '请先填写必填项：' + (missing || []).join('、');
      box.classList.remove('hidden');
    }

    function clearConfigGenParamError() {
      const box = document.getElementById('configGenParamError');
      if (box) {
        box.textContent = '';
        box.classList.add('hidden');
      }
      CONFIG_GEN_REQUIRED_FIELDS.forEach((field) => {
        const input = document.getElementById(field.id);
        const wrap = input && input.closest ? input.closest('.config-gen-field') : null;
        if (wrap) wrap.classList.remove('is-invalid');
      });
      configGenSerialInputs().forEach((input) => {
        const wrap = input.closest ? input.closest('.config-gen-field') : null;
        if (wrap) wrap.classList.remove('is-invalid');
      });
    }

    function configGenSlot(number) {
      return 32 * (number % 4) + 2 * Math.floor(number / 4);
    }

    function configGenPad2(value) {
      return String(value).padStart(2, '0');
    }

    // 模块文本 -> category：只取开头的两位编码，未知编码返回空串（结果区会提示）
    function configGenCategory(moduleText) {
      const text = sanitizeChannelText(moduleText);
      if (!text) return '';
      const match = /^0*(\d{1,2})/.exec(text);
      if (!match) return '';
      return CONFIG_GEN_CATEGORY_BY_CODE[configGenPad2(Number(match[1]))] || '';
    }

    // 读取一行里的字段；列定义被自定义改名时按表头文案兜底
    function configGenRowText(row, key, labelPattern) {
      const direct = sanitizeChannelText(scText(row, key));
      if (direct) return direct;
      if (!labelPattern) return '';
      const cols = typeof getSamplingChannelOnlineCols === 'function' ? getSamplingChannelOnlineCols() : [];
      for (let i = 0; i < cols.length; i += 1) {
        const col = cols[i];
        if (!col || !col.key || col.key === key) continue;
        if (!labelPattern.test(String(col.label || ''))) continue;
        const value = sanitizeChannelText(scText(row, col.key));
        if (value) return value;
      }
      return '';
    }

    // 支持 SPM1_CH07 / SPM1CH7 / SPM1-CH7 / CH07（无芯片前缀时归到默认芯片）
    function configGenParseChannel(value, defaultChip) {
      const text = String(value == null ? '' : value).replace(/[\s_\-－]+/g, '').toUpperCase();
      if (!text) return null;
      let match = /^(SPM\d+)CH(\d{1,3})$/.exec(text);
      if (match) return { chip: match[1], number: Number(match[2]) };
      match = /^CH(\d{1,3})$/.exec(text);
      if (match) return { chip: defaultChip || 'SPM1', number: Number(match[1]) };
      return { invalid: true };
    }

    // 采样电阻：容忍 20 / 20mΩ / 20 mΩ 这类写法，取值与参考配置一致（mΩ 数值）
    function configGenParseResistor(value) {
      const text = String(value == null ? '' : value).replace(/[\s,，]/g, '');
      const match = /\d+(?:\.\d+)?/.exec(text);
      if (!match) return NaN;
      const number = Number(match[0]);
      return Number.isFinite(number) && number > 0 ? number : NaN;
    }

    function configGenCompareChip(a, b) {
      const na = Number((String(a).match(/\d+/) || ['0'])[0]);
      const nb = Number((String(b).match(/\d+/) || ['0'])[0]);
      if (na !== nb) return na - nb;
      return String(a).localeCompare(String(b));
    }

    // 单条 I 通道（coupling 指向同组 V 通道）
    function configGenEntryI(entry) {
      return {
        category: entry.category,
        coupling: entry.name + '_V',
        sense: entry.sense,
        disabled: entry.disabled,
        resistor: entry.resistor,
        gain: 1,
        channel: entry.channel,
        chipsel: 0,
        name: entry.name + '_I',
        type: 'I',
        description: entry.description || '',
      };
    }

    // 单条 V 通道（占 I 通道的下一个槽位）
    function configGenEntryV(entry) {
      return {
        category: entry.category,
        description: entry.description || '',
        disabled: entry.disabled,
        sense: entry.sense,
        resistor: entry.resistor,
        channel: entry.channel + 1,
        gain: 1,
        name: entry.name + '_V',
        type: 'V',
        chipsel: 0,
      };
    }

    // 采样通道行 -> 每个芯片的通道占用表 + 跳过原因
    function buildConfigGenPlan(rows, options) {
      const opts = options || {};
      const defaultChip = opts.defaultChip || 'SPM1';
      const groups = new Map();
      const skipped = [];
      let lastModule = '';
      let assigned = 0;

      (Array.isArray(rows) ? rows : []).forEach((row) => {
        if (!row) return;
        const moduleText = sanitizeChannelText(scText(row, 'module')) || lastModule;
        lastModule = moduleText;

        const channelText = configGenRowText(row, 'qc_channel', /采样通道\s*qc|qc\s*通道|^qc/i);
        if (!channelText) return;   // 没分配采样通道的行（合并项 / 不测 / 空行）直接忽略

        const spec = configGenParseChannel(channelText, defaultChip);
        if (!spec) return;
        if (spec.invalid) {
          skipped.push({ label: channelText, reason: '通道写法无法识别（应为 SPM1_CH07 / SPM2_CH42）' });
          return;
        }
        if (spec.number >= CONFIG_GEN_ANALOG_CHANNELS) {
          skipped.push({ label: channelText, reason: '通道号超出 CH00~CH47（SPMv4 模拟通道上限）' });
          return;
        }
        const priority = sanitizeChannelText(scText(row, 'priority'));
        if (/^(合并|不测)/.test(priority)) {
          skipped.push({ label: channelText, reason: '优先级为「' + priority + '」，不单独占用采样通道' });
          return;
        }
        const netMinus = configGenRowText(row, 'net_minus', /net\s*[-−]|net\s*minus/i);
        if (!netMinus || /^[-—–/]+$/.test(netMinus)) {
          skipped.push({ label: channelText, reason: '「采样通道 NET-」为空，无法生成通道名' });
          return;
        }
        const resistorText = configGenRowText(row, 'resistor', /采样电阻|电阻选型|^电阻$|阻值/i);
        const resistor = configGenParseResistor(resistorText);
        if (!Number.isFinite(resistor)) {
          skipped.push({ label: channelText, reason: '「采样电阻」缺失或非法（' + (resistorText || '空') + '）' });
          return;
        }

        const chipName = spec.chip;
        if (!groups.has(chipName)) groups.set(chipName, new Map());
        const used = groups.get(chipName);
        if (used.has(spec.number)) {
          skipped.push({ label: channelText, reason: '通道号重复，保留首次出现的行' });
          return;
        }
        used.set(spec.number, {
          net: netMinus,
          resistor: resistor,
          category: configGenCategory(moduleText),
          lowResistor: resistor < 1,
        });
        assigned += 1;
      });

      const chips = Array.from(groups.keys()).sort(configGenCompareChip).map((chipName) => {
        const used = groups.get(chipName);
        const channels = [];
        let lowResistors = 0;
        let uncategorized = 0;

        for (let number = 0; number < CONFIG_GEN_ANALOG_CHANNELS; number += 1) {
          const slot = configGenSlot(number);
          const base = chipName + '_CH' + configGenPad2(number) + '_';
          const hit = used.get(number);
          if (hit) {
            if (hit.lowResistor) lowResistors += 1;
            if (!hit.category) uncategorized += 1;
            const entry = { category: hit.category, sense: number, disabled: 0, resistor: hit.resistor, channel: slot, name: base + hit.net };
            channels.push(configGenEntryI(entry));
            // 与参考配置一致：有效通道的 V 通道固定 1000（I 通道才用采样电阻）
            channels.push(configGenEntryV({
              category: entry.category,
              sense: entry.sense,
              disabled: entry.disabled,
              resistor: 1000,
              channel: entry.channel,
              name: entry.name,
            }));
          } else {
            // 空槽：与参考配置一致，补 disabled 占位，名字不带网络名
            const entry = { category: 'NULL', sense: number, disabled: 1, resistor: 1, channel: slot, name: base };
            channels.push(configGenEntryI(entry));
            channels.push(configGenEntryV({ category: entry.category, sense: entry.sense, disabled: entry.disabled, resistor: 1000, channel: entry.channel, name: entry.name }));
          }
        }

        for (let bank = 0; bank < 4; bank += 1) {
          for (let index = 0; index < 4; index += 1) {
            const number = 48 + bank + index * 4;
            const slot = configGenSlot(number);
            const isPrimary = index === 0;
            const description = isPrimary ? 'SPMV4 Test Ch: Expect ' + CONFIG_GEN_TEST_CURRENTS[bank] + 'mA +/- 5%' : '';
            // 首个测试通道 200Ω；SENSE63 沿用参考配置的 20Ω，其余 1000Ω
            const resistor = isPrimary ? 200 : (number === 63 ? 20 : 1000);
            const category = isPrimary ? 'Test Channels' : '';
            const name = 'SPM_SENSE' + number;
            channels.push(configGenEntryI({ category: category, sense: number, disabled: 1, resistor: resistor, channel: slot, name: name, description: description }));
            channels.push(configGenEntryV({ category: category, sense: number, disabled: 1, resistor: 1000, channel: slot, name: name, description: description }));
          }
        }

        CONFIG_GEN_MARKERS.forEach((name, index) => {
          channels.push({ category: '', disabled: 1, description: '', chipsel: 0, name: name, type: 'G', channel: 128 + index });
        });

        // 与参考配置一致：按 channel 升序排列（0 ~ 130 连续）
        channels.sort((a, b) => a.channel - b.channel);

        return {
          name: chipName,
          used: used.size,
          empty: CONFIG_GEN_ANALOG_CHANNELS - used.size,
          records: channels.length,
          channels: channels,
          lowResistors: lowResistors,
          uncategorized: uncategorized,
        };
      });

      return { chips: chips, skipped: skipped, assigned: assigned };
    }

    // 旧版单输入框「起始位号」的递增规则，仅用于把旧缓存迁移成按芯片的卡位号映射
    function configGenSerialAt(base, offset) {
      const text = String(base == null ? '' : base).trim();
      if (!text) return '';
      const match = /^(.*?)(\d+)$/.exec(text);
      if (!match) return offset ? text + '_' + (offset + 1) : text;
      const prefix = match[1];
      const digits = match[2];
      return prefix + String(Number(digits) + offset).padStart(digits.length, '0');
    }

    // 从通道数据识别实际会生成文件的 SPM 芯片（与 buildConfigGenPlan 的收录条件保持一致）
    function configGenDetectChips(rows) {
      if (!Array.isArray(rows) || !rows.length) return [];
      try {
        const plan = buildConfigGenPlan(rows, { defaultChip: 'SPM1' });
        return (plan.chips || []).map((chip) => chip.name);
      } catch (error) {
        return [];
      }
    }

    // 取某个芯片当前应显示的卡位号：已填值优先，其次用旧版起始位号按顺序递增兜底
    function configGenSerialValueFor(chip, index) {
      if (configGenSerials && configGenSerials[chip]) return configGenSerials[chip];
      if (configGenLegacySerial) return configGenSerialAt(configGenLegacySerial, index);
      return '';
    }

    // 按识别到的芯片动态渲染卡位号输入框；芯片集合不变时只同步值，保留用户输入与焦点
    function syncConfigGenSerialFields() {
      const container = document.getElementById('configGenSerialFields');
      const empty = document.getElementById('configGenSerialEmpty');
      if (!container || !empty) return;
      // 防御：页面早期初始化可能在 var 赋值前就调到本函数
      configGenSerials = configGenSerials || {};
      configGenRenderedChips = configGenRenderedChips || [];
      const chips = configGenDetectChips(state.samplingChannelOnlineRows);
      const same = chips.length === configGenRenderedChips.length
        && chips.every((chip, index) => chip === configGenRenderedChips[index]);

      if (!same) {
        configGenRenderedChips = chips.slice();
        if (!chips.length) {
          container.innerHTML = '';
        } else {
          container.innerHTML = chips.map((chip, index) => {
            const value = configGenSerialValueFor(chip, index);
            if (value) configGenSerials[chip] = value;
            return '<label class="config-gen-field" data-chip-field="' + escapeHtml(chip) + '">'
              + '<span>' + escapeHtml(chip) + ' 卡位号 <i class="config-gen-required">*</i></span>'
              + '<input type="text" class="config-gen-serial-input" data-chip="' + escapeHtml(chip) + '"'
              + ' value="' + escapeHtml(value) + '" placeholder="示例：J5800" autocomplete="off" aria-required="true" />'
              + '</label>';
          }).join('');
        }
      } else {
        chips.forEach((chip, index) => {
          const input = container.querySelector('.config-gen-serial-input[data-chip="' + chip + '"]');
          if (!input) return;
          const expected = configGenSerialValueFor(chip, index);
          if (String(input.value || '').trim() !== expected) input.value = expected;
        });
      }
      container.classList.toggle('hidden', chips.length === 0);
      empty.classList.toggle('hidden', chips.length > 0);
    }

    function configGenLabel(project, chip, serial) {
      return [project, chip, serial]
        .map((part) => String(part == null ? '' : part).trim())
        .filter(Boolean)
        .join('_')
        .replace(/[\\/:*?"<>|\s]+/g, '_');
    }

    function configGenDateStamp(date) {
      const pad = (value) => String(value).padStart(2, '0');
      return pad(date.getMonth() + 1) + '/' + pad(date.getDate()) + '/' + String(date.getFullYear()).slice(-2)
        + ' ' + pad(date.getHours()) + ':' + pad(date.getMinutes()) + ':' + pad(date.getSeconds());
    }

    // 参考配置里的 JSON 缩进是 1 个空格
    function configGenStringify(payload) {
      return JSON.stringify(payload, null, 1) + '\n';
    }

    function buildConfigGenFiles(plan, options) {
      const opts = options || {};
      const serials = opts.serials || {};
      return plan.chips.map((chip) => {
        const label = configGenLabel(opts.project, chip.name, serials[chip.name] || '');
        const content = {
          label: label,
          target: opts.platform,
          description: label,
          platform: opts.platform,
          dab: opts.dab,
          version: 6,
          channels: chip.channels,
        };
        return {
          chip: chip.name,
          label: label,
          fileName: 'custom/' + label + '.conf',
          used: chip.used,
          empty: chip.empty,
          records: chip.records,
          lowResistors: chip.lowResistors,
          uncategorized: chip.uncategorized,
          content: content,
        };
      });
    }

    function buildConfigGenPackage(files) {
      return {
        files: files.map((file) => ({ fileName: file.fileName, content: file.content })),
        date: configGenDateStamp(new Date()),
        description: CONFIG_GEN_PACKAGE_DESC,
      };
    }

    function describeConfigGenError(error) {
      const code = error && error.code;
      if (code === 'NO_CHANNEL') return '未解析到任何 SPM 通道，请确认「采样通道QC」列填的是 SPM1_CH07 形式';
      return (error && error.message) ? error.message : '配置文件生成失败';
    }

    async function handleConfigGenGenerate() {
      const button = document.getElementById('configGenBtn');
      if (!button || configGenState.busy) return;
      // 必填参数：静态两项（项目名称、平台 / Target）+ 每个已识别 SPM 芯片的卡位号，任一为空就拦下，不生成文件
      const params = validateConfigGenParams();
      if (!params.ok) {
        showConfigGenParamError(params.missing);
        if (params.firstInput) params.firstInput.focus();
        return;
      }
      clearConfigGenParamError();
      const project = configGenFieldValue('configGenProject');
      const platform = configGenFieldValue('configGenPlatform');
      // DAB 固定 spmv4（全小写），不接受用户输入
      const dab = CONFIG_GEN_DAB_FIXED;
      // 从动态输入框收集 { SPM1: 'J5800', SPM2: 'J5801' } 形式的卡位号映射
      const serials = {};
      configGenSerialInputs().forEach((input) => {
        serials[input.dataset.chip] = String(input.value == null ? '' : input.value).trim();
      });

      configGenState.busy = true;
      const label = document.getElementById('configGenBtnLabel');
      if (label) label.textContent = '正在生成…';
      button.disabled = true;
      button.classList.remove('is-ready');
      try {
        // 数据源与上方「采样通道梳理」共用：本地文档导入 / 在线录入的通道数据
        const rows = (state.samplingChannelOnlineRows || []).slice();
        if (!rows.length) {
          throw Object.assign(new Error('没有可用的采样通道数据，请先在上方「采样通道梳理」导入本地文档或在线录入'), { code: 'NO_ROWS' });
        }

        const plan = buildConfigGenPlan(rows, { defaultChip: 'SPM1' });
        if (!plan.chips.length) throw Object.assign(new Error('未解析到 SPM 通道'), { code: 'NO_CHANNEL' });

        const files = buildConfigGenFiles(plan, { project: project, serials: serials, platform: platform, dab: dab });
        const date = configGenDateStamp(new Date());
        files.forEach((file) => {
          file.json = configGenStringify({
            files: [{ fileName: file.fileName, content: file.content }],
            date: date,
            description: CONFIG_GEN_PACKAGE_DESC,
          });
        });
        configGenState.files = files;
        configGenState.packageJson = configGenStringify(buildConfigGenPackage(files));
        configGenState.meta = { project: project, serials: serials, platform: platform, dab: dab, date: date };
        configGenState.plan = plan;
        renderConfigGenResult({ files: files, plan: plan });

        const badge = document.getElementById('configGenBadge');
        if (badge) {
          badge.textContent = '已生成 ' + files.length + ' 个';
          badge.classList.remove('is-ready');
          badge.classList.add('is-done');
        }
        const allBtn = document.getElementById('configGenDownloadAll');
        if (allBtn) allBtn.classList.remove('hidden');
        configGenSaved = null;
        renderConfigGenSaveButton();
        persistConfigGenOptions(collectConfigGenOptions());
      } catch (error) {
        renderConfigGenError(describeConfigGenError(error));
      } finally {
        configGenState.busy = false;
        if (label) label.textContent = '生成配置文件';
        updateConfigGenAvailability();
      }
    }

    function renderConfigGenError(message) {
      const box = document.getElementById('configGenResult');
      if (!box) return;
      box.innerHTML = '<div class="config-gen-error"><span class="material-symbols-outlined">error</span>'
        + escapeHtml(message) + '</div>';
      box.classList.remove('hidden');
    }

    function renderConfigGenResult(result) {
      const box = document.getElementById('configGenResult');
      if (!box) return;
      const files = result.files || [];
      const plan = result.plan || { chips: [], skipped: [] };
      const usedTotal = files.reduce((sum, file) => sum + file.used, 0);
      const emptyTotal = files.reduce((sum, file) => sum + file.empty, 0);
      const recordTotal = files.reduce((sum, file) => sum + file.records, 0);
      const lowResistorTotal = files.reduce((sum, file) => sum + (file.lowResistors || 0), 0);
      const uncategorizedTotal = files.reduce((sum, file) => sum + (file.uncategorized || 0), 0);
      const occupancy = files.map((file) => file.chip + ' ' + file.used + '/' + CONFIG_GEN_ANALOG_CHANNELS).join(' · ');

      const stats = '<div class="config-gen-summary">'
        + '<span class="config-gen-stat"><b>' + files.length + '</b> 个配置文件</span>'
        + '<span class="config-gen-stat"><b>' + usedTotal + '</b> 组有效通道</span>'
        + '<span class="config-gen-stat"><b>' + recordTotal + '</b> 条通道记录</span>'
        + (emptyTotal ? '<span class="config-gen-stat is-warn"><b>' + emptyTotal + '</b> 个空槽已占位</span>' : '')
        + (plan.skipped.length ? '<span class="config-gen-stat is-warn"><b>' + plan.skipped.length + '</b> 行已跳过</span>' : '')
        + '</div>';

      const cards = files.map((file, index) => (
        '<article class="config-file-card">'
        + '<div class="config-file-head">'
        + '<span class="config-file-icon"><span class="material-symbols-outlined">description</span></span>'
        + '<div class="config-file-title">'
        + '<strong>' + escapeHtml(file.fileName) + '</strong>'
        + '<small>' + escapeHtml(file.chip) + ' · 有效 ' + file.used + '/' + CONFIG_GEN_ANALOG_CHANNELS
        + ' 组 · 空槽 ' + file.empty + ' 组 · 共 ' + file.records + ' 条</small>'
        + '</div>'
        + '</div>'
        + '<div class="config-file-actions">'
        + '<button type="button" class="config-file-download" data-cfg-action="download" data-cfg-index="' + index + '">'
        + '<span class="material-symbols-outlined">download</span>下载 .conf</button>'
        + '<button type="button" data-cfg-action="copy" data-cfg-index="' + index + '">'
        + '<span class="material-symbols-outlined">content_copy</span>复制</button>'
        + '<button type="button" data-cfg-action="preview" data-cfg-index="' + index + '">'
        + '<span class="material-symbols-outlined">code</span>预览</button>'
        + '</div>'
        + '<pre class="config-file-preview hidden" data-cfg-preview="' + index + '"></pre>'
        + '</article>'
      )).join('');

      const notes = [];
      if (occupancy) notes.push('通道占用：' + occupancy);
      if (lowResistorTotal) notes.push(lowResistorTotal + ' 组采样电阻小于 1，请确认单位是否为 mΩ');
      if (uncategorizedTotal) notes.push(uncategorizedTotal + ' 组未匹配到标准模块编码（category 为空）');

      let warns = '';
      if (plan.skipped.length) {
        const shown = plan.skipped.slice(0, 20);
        const rest = plan.skipped.length - shown.length;
        warns = '<div class="config-gen-warns">'
          + '<strong><span class="material-symbols-outlined">warning</span>以下行未参与生成</strong>'
          + '<ul>'
          + shown.map((item) => '<li>' + escapeHtml(item.label) + '：' + escapeHtml(item.reason) + '</li>').join('')
          + (rest > 0 ? '<li>… 还有 ' + rest + ' 行未列出</li>' : '')
          + '</ul></div>';
      }

      box.innerHTML = stats
        + '<div class="config-file-list">' + cards + '</div>'
        + (notes.length
          ? '<p class="config-gen-hint"><span class="material-symbols-outlined">info</span>' + escapeHtml(notes.join('；')) + '</p>'
          : '')
        + (configGenSaved
          ? '<p class="auto-gen-saved-hint"><span class="material-symbols-outlined">task_alt</span><span>已保存到「项目模板管理」：'
            + escapeHtml(configGenSaved.name) + ' · v' + escapeHtml(String(configGenSaved.version)) + '</span></p>'
          : '')
        + warns;
      box.classList.remove('hidden');
    }

    // v75：工具栏保存按钮（管理员可用），把本次生成的全部 .conf + 包 JSON 打成 zip 存进项目模板管理
    function renderConfigGenSaveButton() {
      const button = document.getElementById('configGenSaveToLibrary');
      if (!button) return;
      const hasFiles = configGenState.files.length > 0;
      const isAdmin = Boolean(window.powerAuth && window.powerAuth.isAdmin && window.powerAuth.isAdmin());
      if (!hasFiles) {
        button.classList.add('hidden');
        return;
      }
      button.classList.remove('hidden');
      if (!isAdmin) {
        button.disabled = true;
        button.innerHTML = '<span class="material-symbols-outlined text-sm">cloud_upload</span>仅管理员可保存';
        return;
      }
      if (configGenSaved) {
        button.disabled = true;
        button.innerHTML = '<span class="material-symbols-outlined text-sm">task_alt</span>已保存 v'
          + escapeHtml(String(configGenSaved.version));
        return;
      }
      button.disabled = false;
      button.innerHTML = '<span class="material-symbols-outlined text-sm">cloud_upload</span>保存到项目模板管理';
    }

    async function saveConfigGenToLibrary() {
      const files = configGenState.files;
      if (!files.length) return;
      if (!(window.powerAuth && window.powerAuth.isAdmin && window.powerAuth.isAdmin())) {
        alert('只有管理员邮箱账号可以保存到项目模板管理。');
        return;
      }
      const meta = configGenState.meta || {};
      const project = String(meta.project || configGenFieldValue('configGenProject') || builderProjectName || '').trim();
      if (!project) {
        alert('请先填写项目名称并重新生成配置文件。');
        return;
      }
      const button = document.getElementById('configGenSaveToLibrary');
      if (button) {
        button.disabled = true;
        button.innerHTML = '<span class="material-symbols-outlined text-sm animate-spin">progress_activity</span>正在保存…';
      }
      try {
        const zipFiles = files.map((file) => ({
          name: String(file.fileName || '').split('/').pop(),
          content: file.json,
        }));
        const packageName = project.replace(/[\\/:*?"<>|\s]+/g, '_') + '_config_package.json';
        zipFiles.push({ name: packageName, content: configGenState.packageJson || configGenStringify(buildConfigGenPackage(files)) });
        const zipBlob = buildZipBlob(zipFiles);
        const fileName = project.replace(/[\\/:*?"<>|\s]+/g, '_') + '_配置文件.zip';
        const version = nextConfigSaveVersion();
        const file = new File([zipBlob], fileName, { type: 'application/zip' });
        const projectId = activeBuilderProjectId();
        const record = await saveTemplate(file, project, {
          version: version,
          kind: TEMPLATE_KIND_CONFIG,
          projectId: projectId,
        });
        const savedVersion = Number(record.version) || version;
        putBuilderSource(record.id, {
          name: project,
          version: savedVersion,
          projectId: projectId,
          rootId: configBuilderEditing && configBuilderEditing.rootId ? configBuilderEditing.rootId : record.id,
          artifact: TEMPLATE_KIND_CONFIG,
          channels: (state.samplingChannelOnlineRows || []).map((row) => Object.assign({}, row)),
          config: collectConfigGenOptions(),
          files: files.length,
          savedAt: Date.now(),
        });
        configBuilderEditing = {
          templateId: record.id,
          version: savedVersion,
          rootId: configBuilderEditing && configBuilderEditing.rootId ? configBuilderEditing.rootId : record.id,
          name: project,
        };
        configGenSaved = { id: record.id, name: project, version: savedVersion, at: Date.now() };
        snapshotActiveBuilderProject();
        renderConfigGenSaveButton();
        renderConfigGenEditHint();
        renderConfigGenResult({ files: files, plan: configGenState.plan || { chips: [], skipped: [] } });
        await refreshTemplateList();
      } catch (error) {
        console.error(error);
        renderConfigGenError('保存到项目模板管理失败：' + (error && error.message ? error.message : '未知错误'));
      } finally {
        renderConfigGenSaveButton();
      }
    }

    function downloadConfigGenText(text, fileName) {
      const blob = new Blob([text], { type: 'application/json;charset=utf-8' });
      const href = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = href;
      link.download = fileName;
      document.body.appendChild(link);
      link.click();
      link.remove();
      setTimeout(() => URL.revokeObjectURL(href), 1000);
    }

    function copyConfigGenText(text, button) {
      const feedback = () => {
        if (!button) return;
        const original = button.innerHTML;
        button.innerHTML = '<span class="material-symbols-outlined">check</span>已复制';
        setTimeout(() => { button.innerHTML = original; }, 1200);
      };
      const fallback = () => {
        const area = document.createElement('textarea');
        area.value = text;
        area.style.position = 'fixed';
        area.style.opacity = '0';
        document.body.appendChild(area);
        area.select();
        try { document.execCommand('copy'); feedback(); } catch (error) { /* ignore */ }
        area.remove();
      };
      if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(text).then(feedback).catch(fallback);
      } else {
        fallback();
      }
    }

    function handleConfigGenResultClick(event) {
      const target = event.target;
      const button = target && target.closest ? target.closest('button[data-cfg-action]') : null;
      if (!button) return;
      const index = Number(button.dataset.cfgIndex);
      const file = configGenState.files[index];
      if (!file) return;
      const action = button.dataset.cfgAction;
      if (action === 'download') {
        downloadConfigGenText(file.json, file.fileName.split('/').pop());
        return;
      }
      if (action === 'copy') {
        copyConfigGenText(file.json, button);
        return;
      }
      if (action === 'preview') {
        const box = document.querySelector('[data-cfg-preview="' + index + '"]');
        if (!box) return;
        const hidden = box.classList.toggle('hidden');
        if (hidden) return;
        const lines = file.json.split('\n');
        box.textContent = lines.length > 240
          ? lines.slice(0, 240).join('\n') + '\n… 共 ' + lines.length + ' 行，完整内容请下载文件'
          : file.json;
      }
    }

    function downloadAllConfigGenFiles() {
      const files = configGenState.files;
      if (!files.length) return;
      const json = configGenState.packageJson || configGenStringify(buildConfigGenPackage(files));
      const project = configGenState.meta && configGenState.meta.project ? configGenState.meta.project : 'QEPM';
      const safe = project.replace(/[\\/:*?"<>|\s]+/g, '_') || 'QEPM';
      downloadConfigGenText(json, safe + '_config_package.json');
    }

    // 汇总当前生成参数，统一写入 localStorage（新结构：serials 按芯片存卡位号）
    function collectConfigGenOptions() {
      const serials = {};
      configGenSerialInputs().forEach((input) => {
        const chip = input.dataset.chip;
        if (chip) serials[chip] = String(input.value == null ? '' : input.value).trim();
      });
      // 输入框尚未渲染（还没导入数据）时，保留内存里已恢复的映射，避免被一次实时保存清空
      Object.keys(configGenSerials || {}).forEach((chip) => {
        if (serials[chip] === undefined) serials[chip] = configGenSerials[chip];
      });
      return {
        project: configGenFieldValue('configGenProject'),
        serials: serials,
        platform: configGenFieldValue('configGenPlatform'),
        dab: CONFIG_GEN_DAB_FIXED,
      };
    }

    function persistConfigGenOptions(options) {
      try {
        localStorage.setItem(CONFIG_GEN_OPTIONS_KEY, JSON.stringify(options));
        // 新结构（按芯片的卡位号映射）落盘后，旧版单起始位号的迁移即完成使命，
        // 之后新出现的芯片不再自动递增，留空要求显式填写
        if (options && options.serials) configGenLegacySerial = '';
      } catch (error) { /* ignore */ }
    }

    function restoreConfigGenOptions() {
      // DAB 固定 spmv4：任何情况下都强制写回，忽略旧缓存里可能存在的其他写法
      const dabInput = document.getElementById('configGenDab');
      if (dabInput) dabInput.value = CONFIG_GEN_DAB_FIXED;
      let saved = null;
      try {
        const raw = localStorage.getItem(CONFIG_GEN_OPTIONS_KEY);
        if (raw) saved = JSON.parse(raw);
      } catch (error) { saved = null; }
      if (!saved) return;
      [['configGenProject', saved.project], ['configGenPlatform', saved.platform]]
        .forEach((pair) => {
          const el = document.getElementById(pair[0]);
          if (el && pair[1]) el.value = pair[1];
        });
      // 新结构：按芯片保存的卡位号映射
      if (saved.serials && typeof saved.serials === 'object') {
        Object.keys(saved.serials).forEach((chip) => {
          const value = String(saved.serials[chip] == null ? '' : saved.serials[chip]).trim();
          if (value) configGenSerials[chip] = value;
        });
      } else if (saved.serial) {
        // 旧结构：单个起始卡位号，渲染输入框时按芯片顺序自动递增迁移
        configGenLegacySerial = String(saved.serial).trim();
      }
    }

    function updateConfigGenAvailability() {
      const button = document.getElementById('configGenBtn');
      if (!button) return;
      // 通道数据变化后，先同步按芯片动态渲染的卡位号输入框
      if (typeof syncConfigGenSerialFields === 'function') syncConfigGenSerialFields();
      // 页面上更早的初始化会先调到这里，此时 configGenState 还可能没赋值（见上方 var 声明说明）
      const cfg = configGenState || { files: [], busy: false };
      const online = state.samplingChannelOnlineRows.length;
      // 只认上方「采样通道梳理」本地导入 / 在线录入的真实通道数据
      const ready = online > 0;
      const label = document.getElementById('configGenBtnLabel');
      const hint = document.getElementById('configGenHint');
      const badge = document.getElementById('configGenBadge');

      button.disabled = !ready || cfg.busy;
      button.classList.toggle('is-ready', ready && !cfg.busy);
      if (label) {
        label.textContent = online ? '生成配置文件（' + online + ' 条记录）' : '生成配置文件';
      }
      if (hint) {
        hint.classList.toggle('is-ready', ready);
        if (!ready) {
          hint.innerHTML = '<span class="material-symbols-outlined">error</span>请先在上方「采样通道梳理」导入本地文档或在线录入通道数据';
        } else {
          hint.innerHTML = '<span class="material-symbols-outlined">check_circle</span>将使用上方「采样通道梳理」已录入的 ' + online + ' 条记录生成';
        }
      }
      if (badge && !cfg.files.length) {
        badge.textContent = ready ? '可生成' : '待生成';
        badge.classList.toggle('is-ready', ready);
      }
    }

    (function initConfigGenPanel() {
      const genBtn = document.getElementById('configGenBtn');
      const allBtn = document.getElementById('configGenDownloadAll');
      const resultBox = document.getElementById('configGenResult');
      const serialFields = document.getElementById('configGenSerialFields');
      restoreConfigGenOptions();
      if (genBtn) genBtn.addEventListener('click', handleConfigGenGenerate);
      const saveBtn = document.getElementById('configGenSaveToLibrary');
      if (saveBtn) saveBtn.addEventListener('click', saveConfigGenToLibrary);
      if (allBtn) allBtn.addEventListener('click', downloadAllConfigGenFiles);
      if (resultBox) resultBox.addEventListener('click', handleConfigGenResultClick);
      // v74：继续编辑 → 还原该项目的平台 / Target 与卡位号
      window.addEventListener('builder-project-load', (event) => {
        const cfg = (event.detail && event.detail.config) || {};
        const nextName = String((event.detail && event.detail.name) || '');
        const projectInput = document.getElementById('configGenProject');
        if (projectInput) projectInput.value = cfg.project || nextName;
        const platformInput = document.getElementById('configGenPlatform');
        if (platformInput) platformInput.value = cfg.platform || '';
        Object.keys(configGenSerials || {}).forEach((chip) => { delete configGenSerials[chip]; });
        configGenLegacySerial = '';
        if (cfg.serials && typeof cfg.serials === 'object') {
          Object.keys(cfg.serials).forEach((chip) => {
            const value = String(cfg.serials[chip] == null ? '' : cfg.serials[chip]).trim();
            if (value) configGenSerials[chip] = value;
          });
        }
        configGenRenderedChips = [];
        if (typeof syncConfigGenSerialFields === 'function') syncConfigGenSerialFields();
        Array.from(document.querySelectorAll('#configGenSerialFields .config-gen-field')).forEach((wrap) => wrap.classList.remove('is-invalid'));
        configGenState = { busy: false, files: [], packageJson: '', meta: null };
        configGenSaved = null;
        renderConfigGenSaveButton();
        renderConfigGenEditHint();
        if (resultBox) {
          resultBox.innerHTML = '';
          resultBox.classList.add('hidden');
        }
        if (allBtn) allBtn.classList.add('hidden');
        const badge = document.getElementById('configGenBadge');
        if (badge) {
          badge.textContent = state.samplingChannelOnlineRows.length ? '可生成' : '待生成';
          badge.classList.toggle('is-ready', state.samplingChannelOnlineRows.length > 0);
          badge.classList.remove('is-done');
        }
        clearConfigGenParamError();
        persistConfigGenOptions(collectConfigGenOptions());
        updateConfigGenAvailability();
      });

      // v72：新建项目 → 项目名称默认带入，平台 / 卡位号清空（只留 placeholder 示例），
      // 同时清掉上一个项目的生成结果与缓存参数
      window.addEventListener('builder-project-change', (event) => {
        const nextName = String((event.detail && event.detail.name) || '');
        const projectInput = document.getElementById('configGenProject');
        if (projectInput) projectInput.value = nextName;
        const platformInput = document.getElementById('configGenPlatform');
        if (platformInput) platformInput.value = '';
        Array.from(document.querySelectorAll('#configGenSerialFields .config-gen-field')).forEach((wrap) => wrap.classList.remove('is-invalid'));
        Object.keys(configGenSerials || {}).forEach((chip) => { delete configGenSerials[chip]; });
        configGenLegacySerial = '';
        if (typeof syncConfigGenSerialFields === 'function') syncConfigGenSerialFields();
        configGenState = { busy: false, files: [], packageJson: '', meta: null };
        configGenSaved = null;
        renderConfigGenSaveButton();
        if (resultBox) {
          resultBox.innerHTML = '';
          resultBox.classList.add('hidden');
        }
        if (allBtn) allBtn.classList.add('hidden');
        const badge = document.getElementById('configGenBadge');
        if (badge) {
          badge.textContent = state.samplingChannelOnlineRows.length ? '可生成' : '待生成';
          badge.classList.toggle('is-ready', state.samplingChannelOnlineRows.length > 0);
          badge.classList.remove('is-done');
        }
        clearConfigGenParamError();
        persistConfigGenOptions(collectConfigGenOptions());
        updateConfigGenAvailability();
      });
      // 静态必填项一旦补上就撤掉红框；全部填完隐藏汇总提示，并实时保存
      CONFIG_GEN_REQUIRED_FIELDS.forEach((field) => {
        const input = document.getElementById(field.id);
        if (!input) return;
        input.addEventListener('input', () => {
          const wrap = input.closest ? input.closest('.config-gen-field') : null;
          if (wrap && input.value.trim()) wrap.classList.remove('is-invalid');
          if (validateConfigGenParams().ok) clearConfigGenParamError();
          // 手填的值随时记住，刷新后还能复现
          persistConfigGenOptions(collectConfigGenOptions());
        });
      });
      // 卡位号输入框是动态渲染的，用事件委托统一处理输入 / 红框撤销 / 实时保存
      if (serialFields) {
        serialFields.addEventListener('input', (event) => {
          const input = event.target && event.target.closest
            ? event.target.closest('.config-gen-serial-input') : null;
          if (!input) return;
          const chip = input.dataset.chip;
          if (chip) configGenSerials[chip] = String(input.value == null ? '' : input.value).trim();
          const wrap = input.closest ? input.closest('.config-gen-field') : null;
          if (wrap && input.value.trim()) wrap.classList.remove('is-invalid');
          if (validateConfigGenParams().ok) clearConfigGenParamError();
          persistConfigGenOptions(collectConfigGenOptions());
        });
      }
      syncConfigGenSerialFields();
      updateConfigGenAvailability();
    })();

    // Local document import wiring.
    if (els.samplingChannelLocalFile) {
      els.samplingChannelLocalFile.addEventListener('change', (event) => {
        const file = event.target.files && event.target.files[0];
        if (file) handleSamplingChannelLocalFile(file);
      });
    }

    // Cloud document import wiring：飞书用户身份 OAuth 授权 + Supabase 代理取数。
    (function initCloudImport() {
      const urlInput = document.getElementById('samplingChannelCloudUrl');
      const importBtn = document.getElementById('samplingChannelCloudImportBtn');
      const sheetPicker = document.getElementById('samplingChannelCloudSheetPicker');
      const sheetSelect = document.getElementById('samplingChannelCloudSheetSelect');
      const authBtn = document.getElementById('samplingChannelCloudAuthBtn');
      const signoutBtn = document.getElementById('samplingChannelCloudSignoutBtn');
      if (importBtn) importBtn.addEventListener('click', () => { beginCloudImport(); });
      if (urlInput) {
        urlInput.addEventListener('keydown', (event) => {
          if (event.key !== 'Enter') return;
          event.preventDefault();
          beginCloudImport();
        });
        // 输入新链接时，作废上一次读取到的工作表列表与选择
        urlInput.addEventListener('input', () => {
          if (cloudImportState.busy) return;
          if (sheetPicker) sheetPicker.classList.add('hidden');
          if (sheetSelect) sheetSelect.innerHTML = '';
          cloudImportState.docToken = '';
          cloudImportState.sheetId = '';
          cloudImportState.sheets = [];
          setCloudImportButtonLabel(CLOUD_IMPORT_DEFAULT_LABEL);
          setCloudImportStatus('', '');
        });
      }
      if (sheetSelect) {
        sheetSelect.addEventListener('change', () => {
          if (cloudImportState.busy) return;
          const sheet = cloudImportState.sheets.find((item) => item && item.sheetId === sheetSelect.value);
          cloudImportState.sheetId = sheetSelect.value;
          if (sheet) setCloudImportStatus('已选择工作表「' + sheet.title + '」，点击「读取所选工作表」导入', '');
        });
      }
      if (authBtn) authBtn.addEventListener('click', handleCloudAuthButton);
      if (signoutBtn) signoutBtn.addEventListener('click', signOutFeishu);
      updateCloudAuthUi();
      loadFeishuOAuthConfig().catch(() => {});
      handleFeishuOAuthCallback();
    })();

    // 通道列表预览：点优先级统计标签筛选，点「通道总数」恢复全部
    (function initChannelPreviewFilter() {
      const statsEl = document.getElementById('samplingChannelPreviewStats');
      if (!statsEl) return;
      statsEl.addEventListener('click', (event) => {
        const chip = event.target && event.target.closest ? event.target.closest('[data-sc-filter]') : null;
        if (!chip) return;
        const key = chip.getAttribute('data-sc-filter') || '';
        scPreviewFilter = (!key || scPreviewFilter === key) ? '' : key;
        renderChannelPreview();
        const tableWrap = document.querySelector('#samplingChannelPreview .sc-preview-table-wrap');
        if (tableWrap) tableWrap.scrollTop = 0;
      });
    })();

    // Load saved draft
    loadSamplingChannelOnlineDraft();
    renderAllSamplingChannelOnlineRows();
    renderChannelPreview();
    updateSamplingChannelSectionBadge();
    updateAutoGenAvailability();

    // Toggle logic
    els.samplingChannelOnlineToggle.addEventListener('click', () => {
      const willOpen = els.samplingChannelOnlineForm.classList.contains('hidden');
      els.samplingChannelOnlineForm.classList.toggle('hidden', !willOpen);
      els.samplingChannelOnlineToggle.classList.toggle('is-active', willOpen);
      els.samplingChannelOnlineToggle.setAttribute('aria-expanded', String(willOpen));
      const label = els.samplingChannelOnlineToggle.querySelector('.sampling-channel-online-action > span:first-child');
      if (label) label.textContent = willOpen ? '收起填写模板' : '展开填写模板';
      if (willOpen) {
        renderAllSamplingChannelOnlineRows();
        els.samplingChannelOnlineForm.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
      }
    });

    // Button handlers
    if (els.samplingChannelOnlineAddRow) els.samplingChannelOnlineAddRow.addEventListener('click', addSamplingChannelOnlineRow);
    if (els.samplingChannelOnlineClear) els.samplingChannelOnlineClear.addEventListener('click', clearSamplingChannelOnlineRows);

    // v73：新建项目 → 不继承上一个项目的采样通道缓存（内存里的行 + localStorage 草稿一起清空）
    window.addEventListener('builder-project-change', (event) => {
      const detail = event.detail || {};
      if (!detail.resetChannels) return;
      state.samplingChannelOnlineRows = [];
      clearSamplingChannelOnlineCache();
      renderAllSamplingChannelOnlineRows();
      const badge = document.getElementById('samplingChannelSectionBadge');
      if (badge) badge.textContent = '待录入';
      updateSamplingChannelSectionBadge();
    });

    // v74：从项目模板管理「继续编辑」→ 还原该项目保存时的通道行
    window.addEventListener('builder-project-load', (event) => {
      const detail = event.detail || {};
      const rows = Array.isArray(detail.channels) ? detail.channels : [];
      state.samplingChannelOnlineRows = rows.map((row) => Object.assign({}, row));
      saveSamplingChannelOnlineDraft();
      renderAllSamplingChannelOnlineRows();
      renderChannelPreview();
      updateSamplingChannelSectionBadge();
      updateAutoGenAvailability();
    });

    // Export dropdown
    const exportMainBtn = document.getElementById('samplingChannelOnlineExportCSV');
    const exportToggleBtn = document.getElementById('samplingChannelOnlineExportToggle');
    const exportMenu = document.getElementById('samplingChannelOnlineExportMenu');
    if (exportMainBtn) exportMainBtn.addEventListener('click', exportSamplingChannelOnlineExcel);
    if (exportToggleBtn) exportToggleBtn.addEventListener('click', (event) => { event.stopPropagation(); toggleExportDropdown(); });
    if (exportMenu) exportMenu.addEventListener('click', handleExportFormatClick);

    // Rules edit button
    const rulesEditBtn = document.getElementById('samplingChannelRulesEditBtn');
    const rulesSaveBtn = document.getElementById('samplingChannelRulesSaveBtn');
    const rulesCancelBtn = document.getElementById('samplingChannelRulesCancelBtn');
    if (rulesEditBtn) rulesEditBtn.addEventListener('click', enterRulesEditMode);
    if (rulesSaveBtn) rulesSaveBtn.addEventListener('click', saveRulesFromEditMode);
    if (rulesCancelBtn) rulesCancelBtn.addEventListener('click', exitRulesEditMode);

    // Column management
    const colManageBtn = document.getElementById('samplingChannelOnlineManageCols');
    const colModalClose = document.getElementById('samplingChannelColumnModalClose');
    const colModalSave = document.getElementById('samplingChannelColumnSave');
    const colModalReset = document.getElementById('samplingChannelColumnReset');
    const colModalAdd = document.getElementById('samplingChannelColumnAdd');
    const colModalBackdrop = document.querySelector('#samplingChannelColumnModal .sc-col-modal-backdrop');
    const colList = document.getElementById('samplingChannelColumnList');

    if (colManageBtn) colManageBtn.addEventListener('click', openColumnModal);
    if (colModalClose) colModalClose.addEventListener('click', closeColumnModal);
    if (colModalBackdrop) colModalBackdrop.addEventListener('click', closeColumnModal);
    if (colModalSave) colModalSave.addEventListener('click', saveColumnsFromModal);
    if (colModalReset) colModalReset.addEventListener('click', resetColumnsToDefault);
    if (colModalAdd) colModalAdd.addEventListener('click', handleAddColumn);
    if (colList) colList.addEventListener('click', handleColumnListClick);
  }
  // ---------- 器件功耗数据库 ----------
  if (els.dpdbMenu) {
    const DPDB_MENU_KEY = 'device_power_db_menu_v1';
    const DPDB_DATA_KEY = 'device_power_db_data_v1';
    const DPDB_COLLAPSED_KEY = 'device_power_db_collapsed_v1';
    const DPDB_PREVIEW_MAX_ROWS = 500;
    const DPDB_DOT_CLASSES = ['dot-blue', 'dot-emerald', 'dot-amber'];

    const DPDB_DEFAULT_MENU = [
      { id: 'platform', name: 'Platform', children: [
        { id: 'platform-soc', name: 'SOC' },
        { id: 'platform-pmic', name: 'PMIC' },
        { id: 'platform-ddr', name: 'DDR' },
        { id: 'platform-emmc', name: 'EMMC' },
      ] },
      { id: 'display', name: 'Display', children: [
        { id: 'display-oled', name: 'OLED' },
        { id: 'display-microoled', name: 'MicroOLED' },
      ] },
      { id: 'camera', name: 'Camera', children: [
        { id: 'camera-sensor', name: 'Sensor' },
        { id: 'camera-ois', name: 'OIS' },
        { id: 'camera-af', name: 'AF' },
      ] },
      { id: 'audio', name: 'Audio', children: [
        { id: 'audio-smartpa', name: 'SmartPA' },
        { id: 'audio-mic', name: 'MIC' },
      ] },
      { id: 'rf', name: 'RF', children: [
        { id: 'rf-sdr', name: 'SDR' },
        { id: 'rf-pa', name: 'PA' },
        { id: 'rf-lna', name: 'LNA' },
      ] },
      { id: 'wifi', name: 'WIFI', children: [
        { id: 'wifi-wcn', name: 'WCN' },
        { id: 'wifi-fem', name: 'FEM' },
      ] },
      { id: 'sensor', name: 'Sensor', children: [
        { id: 'sensor-als', name: 'ALS' },
        { id: 'sensor-imu', name: 'IMU' },
        { id: 'sensor-led', name: 'LED' },
        { id: 'sensor-mag', name: 'MAG' },
        { id: 'sensor-touch', name: 'Touch' },
        { id: 'sensor-hall', name: 'Hall' },
      ] },
    ];

    let dpdbMenu = null;      // [{ id, name, children: [{ id, name }] }]
    let dpdbData = null;      // { [nodeId]: { headers: [], rows: [], fileName, updatedAt } }
    let dpdbActiveId = null;  // selected level-2 node id
    let dpdbCollapsed = {};   // { [level1Id]: true }

    function dpdbClone(obj) { return JSON.parse(JSON.stringify(obj)); }

    function dpdbLoadMenu() {
      try {
        const raw = localStorage.getItem(DPDB_MENU_KEY);
        const arr = raw ? JSON.parse(raw) : null;
        if (Array.isArray(arr) && arr.length) { dpdbMenu = arr; return; }
      } catch { /* ignore */ }
      dpdbMenu = dpdbClone(DPDB_DEFAULT_MENU);
    }

    function dpdbSaveMenu() {
      try { localStorage.setItem(DPDB_MENU_KEY, JSON.stringify(dpdbMenu)); } catch { /* ignore */ }
    }

    function dpdbLoadData() {
      try {
        const raw = localStorage.getItem(DPDB_DATA_KEY);
        const obj = raw ? JSON.parse(raw) : null;
        dpdbData = (obj && typeof obj === 'object') ? obj : {};
      } catch { dpdbData = {}; }
    }

    function dpdbSaveData() {
      try {
        localStorage.setItem(DPDB_DATA_KEY, JSON.stringify(dpdbData));
      } catch (err) {
        console.warn('器件功耗数据库保存失败（可能超出浏览器存储上限）：', err);
        alert('本地数据保存失败，可能是单次上传的数据过大已超出浏览器存储上限。请尝试精简表格后重试。');
      }
    }

    // 一级分类的折叠状态持久化（侧栏树刷新后保持原来的展开 / 收起）
    function dpdbLoadCollapsed() {
      try {
        const raw = localStorage.getItem(DPDB_COLLAPSED_KEY);
        if (raw !== null) {
          const obj = JSON.parse(raw);
          dpdbCollapsed = (obj && typeof obj === 'object') ? obj : {};
          return;
        }
      } catch (err) { /* 读取失败时按首次默认处理 */ }
      // 首次进入新版侧栏树：一级分类默认收起，保持侧栏紧凑；用户展开 / 收起后按本地记录还原
      dpdbCollapsed = {};
      dpdbMenu.forEach((group) => { dpdbCollapsed[group.id] = true; });
    }

    function dpdbSaveCollapsed() {
      try { localStorage.setItem(DPDB_COLLAPSED_KEY, JSON.stringify(dpdbCollapsed)); } catch (err) { /* ignore */ }
    }

    function dpdbRememberLastCategory(id) {
      try {
        if (id) localStorage.setItem(FEATURE_LAST_DPDB_KEY, id);
        else localStorage.removeItem(FEATURE_LAST_DPDB_KEY);
      } catch (err) { /* ignore */ }
    }

    // 删除当前选中的分类后：清掉失效的分类路由，停在器件库首页
    function dpdbResetAfterActiveRemoved() {
      dpdbActiveId = null;
      dpdbRememberLastCategory(null);
      if (window.location.hash.indexOf('#/device-db/') === 0) {
        navigateToFeaturePage('devicePowerDbPage');
      } else if (featureCurrentPageId === 'devicePowerDbPage') {
        updateSidebarActiveState('devicePowerDbPage');
      }
    }

    function dpdbFindNode(id) {
      for (const group of dpdbMenu) {
        if (group.id === id) return { level: 1, group };
        const child = (group.children || []).find((c) => c.id === id);
        if (child) return { level: 2, group, child };
      }
      return null;
    }

    function dpdbMakeId(prefix) {
      return prefix + '-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 6);
    }

    function dpdbRequireAdmin() {
      if (!state.isAdmin) { alert('只有管理员可以修改器件功耗数据库。'); return false; }
      return true;
    }

    function dpdbRenderMenu() {
      const container = els.dpdbMenu;
      container.innerHTML = '';
      if (!dpdbMenu.length) {
        const empty = document.createElement('p');
        empty.className = 'dpdb-empty-menu';
        empty.textContent = '暂无分类，请管理员新建一级分类。';
        container.appendChild(empty);
        return;
      }

      dpdbMenu.forEach((group, groupIndex) => {
        const children = group.children || [];
        const isCollapsed = Boolean(dpdbCollapsed[group.id]);
        const activeInGroup = Boolean(dpdbActiveId) && children.some((c) => c.id === dpdbActiveId);
        const dotClass = DPDB_DOT_CLASSES[groupIndex % DPDB_DOT_CLASSES.length];

        const groupEl = document.createElement('div');
        groupEl.className = 'dpdb-group' + (isCollapsed ? ' is-collapsed' : '') + (activeInGroup ? ' has-active' : '');
        groupEl.dataset.groupId = group.id;

        const head = document.createElement('div');
        head.className = 'dpdb-group-head';
        head.innerHTML = ''
          + '<button type="button" class="dpdb-group-toggle" data-action="dpdb-toggle-group" data-id="' + escapeHtml(group.id) + '" aria-expanded="' + (isCollapsed ? 'false' : 'true') + '">'
          + '<span class="material-symbols-outlined dpdb-caret' + (isCollapsed ? ' is-collapsed' : '') + '">expand_more</span>'
          + '<span class="dpdb-group-name">' + escapeHtml(group.name) + '</span>'
          + '<span class="dpdb-group-count">' + children.length + '</span>'
          + '</button>'
          + '<span class="dpdb-group-tools">'
          + '<button type="button" class="dpdb-icon-btn" data-action="dpdb-add-child" data-id="' + escapeHtml(group.id) + '" title="新建二级分类" aria-label="新建二级分类"><span class="material-symbols-outlined">add</span></button>'
          + '<button type="button" class="dpdb-icon-btn" data-action="dpdb-rename-group" data-id="' + escapeHtml(group.id) + '" title="重命名一级分类" aria-label="重命名一级分类"><span class="material-symbols-outlined">edit</span></button>'
          + '<button type="button" class="dpdb-icon-btn dpdb-icon-danger" data-action="dpdb-delete-group" data-id="' + escapeHtml(group.id) + '" title="删除一级分类" aria-label="删除一级分类"><span class="material-symbols-outlined">delete</span></button>'
          + '</span>';
        groupEl.appendChild(head);

        const childWrap = document.createElement('div');
        childWrap.className = 'dpdb-children' + (isCollapsed ? ' hidden' : '');
        if (!children.length) {
          const none = document.createElement('p');
          none.className = 'dpdb-child-empty';
          none.textContent = '暂无二级分类';
          childWrap.appendChild(none);
        }
        children.forEach((child) => {
          const hasData = Boolean(dpdbData[child.id] && (dpdbData[child.id].rows || []).length);
          const isActive = dpdbActiveId === child.id;
          const item = document.createElement('div');
          item.className = 'dpdb-child' + (hasData ? ' has-data' : '');
          item.dataset.childId = child.id;
          item.innerHTML = ''
            + '<button type="button" class="dpdb-child-btn app-sidebar-item app-sidebar-sub-item' + (isActive ? ' is-active' : '') + '" data-action="dpdb-select-child" data-id="' + escapeHtml(child.id) + '"'
            + (isActive ? ' aria-current="true"' : '')
            + (hasData ? ' title="已上传功耗数据"' : '') + '>'
            + '<span class="app-sidebar-dot dpdb-child-dot ' + dotClass + '" aria-hidden="true"></span>'
            + '<span class="dpdb-child-name app-sidebar-txt">' + escapeHtml(child.name) + '</span>'
            + (hasData ? '<span class="material-symbols-outlined dpdb-child-dataicon" aria-hidden="true">check</span>' : '')
            + '</button>'
            + '<span class="dpdb-group-tools">'
            + '<button type="button" class="dpdb-icon-btn" data-action="dpdb-rename-child" data-id="' + escapeHtml(child.id) + '" title="重命名二级分类" aria-label="重命名二级分类"><span class="material-symbols-outlined">edit</span></button>'
            + '<button type="button" class="dpdb-icon-btn dpdb-icon-danger" data-action="dpdb-delete-child" data-id="' + escapeHtml(child.id) + '" title="删除二级分类" aria-label="删除二级分类"><span class="material-symbols-outlined">delete</span></button>'
            + '</span>';
          childWrap.appendChild(item);
        });
        groupEl.appendChild(childWrap);
        container.appendChild(groupEl);
      });
    }

    function dpdbRenderContent() {
      const titleEl = els.dpdbContentTitle;
      const metaEl = els.dpdbContentMeta;
      const emptyEl = document.getElementById('dpdbEmptyState');
      const wrapEl = document.getElementById('dpdbPreviewWrap');
      const headEl = document.getElementById('dpdbPreviewHead');
      const bodyEl = document.getElementById('dpdbPreviewBody');
      const footEl = document.getElementById('dpdbPreviewFoot');
      const uploadLabel = document.getElementById('dpdbUploadBtnLabel');
      const clearBtn = document.getElementById('dpdbClearDataBtn');

      if (!dpdbActiveId) {
        titleEl.textContent = '请选择器件分类';
        metaEl.textContent = '从左侧选择二级分类查看已上传的功耗数据。';
        emptyEl.classList.remove('hidden');
        wrapEl.classList.add('hidden');
        if (uploadLabel) uploadLabel.textContent = '上传数据';
        if (clearBtn) clearBtn.disabled = true;
        return;
      }

      const found = dpdbFindNode(dpdbActiveId);
      if (!found || found.level !== 2) {
        dpdbActiveId = null;
        dpdbRenderContent();
        return;
      }

      const groupName = found.group.name;
      const childName = found.child.name;
      titleEl.textContent = groupName + ' / ' + childName;

      const record = dpdbData[dpdbActiveId];
      const rows = record && Array.isArray(record.rows) ? record.rows : [];
      const headers = record && Array.isArray(record.headers) ? record.headers : [];
      if (uploadLabel) uploadLabel.textContent = rows.length ? '重新上传覆盖' : '上传数据';
      if (clearBtn) clearBtn.disabled = !rows.length;

      if (!rows.length) {
        metaEl.textContent = '该分类下暂无数据。管理员可上传 .xlsx / .csv 文件。';
        emptyEl.classList.remove('hidden');
        wrapEl.classList.add('hidden');
        return;
      }

      const updated = record.updatedAt ? new Date(record.updatedAt) : null;
      metaEl.textContent = '数据来源：' + (record.fileName || '未知文件')
        + (updated ? '｜更新于 ' + updated.toLocaleString() : '')
        + '｜共 ' + rows.length + ' 行 × ' + headers.length + ' 列';

      emptyEl.classList.add('hidden');
      wrapEl.classList.remove('hidden');

      headEl.innerHTML = '<tr>' + headers.map((h) => '<th>' + escapeHtml(h === '' ? '' : String(h)) + '</th>').join('') + '</tr>';
      const shown = rows.slice(0, DPDB_PREVIEW_MAX_ROWS);
      bodyEl.innerHTML = shown.map((row) => '<tr>' + headers.map((_, i) => {
        const v = row[i];
        return '<td>' + escapeHtml(v === undefined || v === null ? '' : String(v)) + '</td>';
      }).join('') + '</tr>').join('');
      if (footEl) {
        footEl.textContent = rows.length > shown.length
          ? ('仅预览前 ' + shown.length + ' 行，共 ' + rows.length + ' 行。完整数据已保存在本地。')
          : ('共 ' + rows.length + ' 行数据，已全部展示。');
      }
    }

    function dpdbRerender() {
      dpdbRenderMenu();
      dpdbRenderContent();
    }

    function dpdbNormalizeGrid(matrix) {
      const cleaned = matrix
        .map((row) => (Array.isArray(row) ? row.map((v) => (v === undefined || v === null ? '' : v)) : []))
        .filter((row) => row.some((v) => String(v).trim() !== ''));
      if (!cleaned.length) return { headers: [], rows: [] };
      const width = cleaned.reduce((max, row) => Math.max(max, row.length), 0);
      const padded = cleaned.map((row) => {
        const next = row.slice();
        while (next.length < width) next.push('');
        return next;
      });
      const headers = padded[0].map((v, i) => (String(v).trim() !== '' ? String(v).trim() : '列' + (i + 1)));
      return { headers, rows: padded.slice(1) };
    }

    async function dpdbParseFile(file) {
      const name = (file.name || '').toLowerCase();
      if (name.endsWith('.csv')) {
        const text = await file.text();
        const parsed = Papa.parse(text.replace(/^\uFEFF/, ''), { skipEmptyLines: 'greedy' });
        return dpdbNormalizeGrid(parsed.data || []);
      }
      if (name.endsWith('.xlsx') || name.endsWith('.xls')) {
        const buffer = await file.arrayBuffer();
        const workbook = await XlsxPopulate.fromDataAsync(buffer);
        const sheet = workbook.sheet(0);
        const used = sheet && sheet.usedRange();
        const values = used ? used.value() : [];
        return dpdbNormalizeGrid(values || []);
      }
      throw new Error('仅支持 .xlsx / .xls / .csv 文件');
    }

    async function dpdbHandleFile(file) {
      if (!file || !dpdbActiveId) return;
      if (!dpdbRequireAdmin()) return;
      const found = dpdbFindNode(dpdbActiveId);
      if (!found || found.level !== 2) return;
      try {
        const parsed = await dpdbParseFile(file);
        if (!parsed.rows.length) {
          alert('文件解析结果为空，请检查文件内容（需要第一行是表头）。');
          return;
        }
        dpdbData[dpdbActiveId] = {
          headers: parsed.headers,
          rows: parsed.rows,
          fileName: file.name,
          updatedAt: new Date().toISOString(),
        };
        dpdbSaveData();
        dpdbRerender();
      } catch (err) {
        console.error(err);
        alert('文件解析失败：' + (err && err.message ? err.message : '未知错误'));
      }
    }

    function dpdbSelectChild(id) {
      const found = dpdbFindNode(id);
      if (!found || found.level !== 2) return;
      // 统一走 hash 路由：右侧内容由路由激活时写入，支持刷新停留、直达与前进后退
      navigateToDeviceDbCategory(found.child.id);
    }

    function dpdbAddGroup() {
      if (!dpdbRequireAdmin()) return;
      const name = window.prompt('请输入一级分类名称：', '新分类');
      if (name === null) return;
      const trimmed = name.trim();
      if (!trimmed) { alert('分类名称不能为空。'); return; }
      dpdbMenu.push({ id: dpdbMakeId('grp'), name: trimmed, children: [] });
      dpdbSaveMenu();
      dpdbRerender();
    }

    function dpdbAddChild(groupId) {
      if (!dpdbRequireAdmin()) return;
      const group = dpdbMenu.find((g) => g.id === groupId);
      if (!group) return;
      const name = window.prompt('请输入二级分类名称（' + group.name + ' 下）：', '新器件');
      if (name === null) return;
      const trimmed = name.trim();
      if (!trimmed) { alert('分类名称不能为空。'); return; }
      group.children = group.children || [];
      group.children.push({ id: dpdbMakeId('dev'), name: trimmed });
      dpdbCollapsed[groupId] = false;
      dpdbSaveCollapsed();
      dpdbSaveMenu();
      dpdbRerender();
    }

    function dpdbRenameGroup(groupId) {
      if (!dpdbRequireAdmin()) return;
      const group = dpdbMenu.find((g) => g.id === groupId);
      if (!group) return;
      const name = window.prompt('重命名一级分类：', group.name);
      if (name === null) return;
      const trimmed = name.trim();
      if (!trimmed) { alert('分类名称不能为空。'); return; }
      group.name = trimmed;
      dpdbSaveMenu();
      dpdbRerender();
    }

    function dpdbRenameChild(childId) {
      if (!dpdbRequireAdmin()) return;
      const found = dpdbFindNode(childId);
      if (!found || found.level !== 2) return;
      const name = window.prompt('重命名二级分类：', found.child.name);
      if (name === null) return;
      const trimmed = name.trim();
      if (!trimmed) { alert('分类名称不能为空。'); return; }
      found.child.name = trimmed;
      dpdbSaveMenu();
      dpdbRerender();
    }

    function dpdbDeleteGroup(groupId) {
      if (!dpdbRequireAdmin()) return;
      const group = dpdbMenu.find((g) => g.id === groupId);
      if (!group) return;
      const childIds = (group.children || []).map((c) => c.id);
      const msg = '确认删除一级分类「' + group.name + '」及其下 ' + childIds.length + ' 个二级分类？'
        + (childIds.length ? '\n其下已上传的数据也会一并删除，且无法恢复。' : '');
      if (!window.confirm(msg)) return;
      const wasActive = childIds.includes(dpdbActiveId);
      dpdbMenu = dpdbMenu.filter((g) => g.id !== groupId);
      childIds.forEach((id) => { delete dpdbData[id]; });
      delete dpdbCollapsed[groupId];
      if (wasActive) dpdbActiveId = null;
      dpdbSaveCollapsed();
      dpdbSaveMenu();
      dpdbSaveData();
      dpdbRerender();
      if (wasActive) dpdbResetAfterActiveRemoved();
    }

    function dpdbDeleteChild(childId) {
      if (!dpdbRequireAdmin()) return;
      const found = dpdbFindNode(childId);
      if (!found || found.level !== 2) return;
      const hasData = Boolean(dpdbData[childId]);
      const msg = '确认删除二级分类「' + found.group.name + ' / ' + found.child.name + '」？'
        + (hasData ? '\n该分类下已上传的数据也会删除，且无法恢复。' : '');
      if (!window.confirm(msg)) return;
      found.group.children = (found.group.children || []).filter((c) => c.id !== childId);
      delete dpdbData[childId];
      const wasActive = dpdbActiveId === childId;
      if (wasActive) dpdbActiveId = null;
      dpdbSaveMenu();
      dpdbSaveData();
      dpdbRerender();
      if (wasActive) dpdbResetAfterActiveRemoved();
    }

    dpdbLoadMenu();
    dpdbLoadData();
    dpdbLoadCollapsed();

    els.dpdbMenu.addEventListener('click', (event) => {
      const btn = event.target.closest('[data-action]');
      if (!btn) return;
      const action = btn.dataset.action;
      const id = btn.dataset.id;
      if (action === 'dpdb-toggle-group') {
        dpdbCollapsed[id] = !dpdbCollapsed[id];
        dpdbSaveCollapsed();
        dpdbRenderMenu();
      } else if (action === 'dpdb-select-child') {
        dpdbSelectChild(id);
      } else if (action === 'dpdb-add-child') {
        dpdbAddChild(id);
      } else if (action === 'dpdb-rename-group') {
        dpdbRenameGroup(id);
      } else if (action === 'dpdb-delete-group') {
        dpdbDeleteGroup(id);
      } else if (action === 'dpdb-rename-child') {
        dpdbRenameChild(id);
      } else if (action === 'dpdb-delete-child') {
        dpdbDeleteChild(id);
      }
    });

    if (els.dpdbAddCategoryBtn) els.dpdbAddCategoryBtn.addEventListener('click', dpdbAddGroup);

    if (els.dpdbUploadBtn && els.dpdbFileInput) {
      els.dpdbUploadBtn.addEventListener('click', () => {
        if (!dpdbRequireAdmin()) return;
        if (!dpdbActiveId) { alert('请先在左侧选择一个二级分类。'); return; }
        els.dpdbFileInput.value = '';
        els.dpdbFileInput.click();
      });
      els.dpdbFileInput.addEventListener('change', () => {
        const file = els.dpdbFileInput.files && els.dpdbFileInput.files[0];
        if (file) dpdbHandleFile(file);
      });
    }

    const dpdbClearBtn = document.getElementById('dpdbClearDataBtn');
    if (dpdbClearBtn) {
      dpdbClearBtn.addEventListener('click', () => {
        if (!dpdbRequireAdmin()) return;
        if (!dpdbActiveId) return;
        const found = dpdbFindNode(dpdbActiveId);
        const label = found && found.level === 2 ? (found.group.name + ' / ' + found.child.name) : '该分类';
        if (!window.confirm('确认清空「' + label + '」下已上传的功耗数据？此操作无法恢复。')) return;
        delete dpdbData[dpdbActiveId];
        dpdbSaveData();
        dpdbRerender();
      });
    }

    // 供 hash 路由读取 / 设置当前二级分类（器件分类树已挪入左侧栏）
    window.__powerDpdb = {
      hasCategory(id) {
        const found = dpdbFindNode(id);
        return Boolean(found && found.level === 2);
      },
      getActiveCategory() {
        return dpdbActiveId || null;
      },
      setActiveCategory(id, options) {
        const found = dpdbFindNode(id);
        if (!found || found.level !== 2) return false;
        dpdbActiveId = found.child.id;
        // 首次直接打开某个二级分类（还没有手动折叠记录）或通过 hash 路由跳转到该分类时，
        // 自动展开它所在的一级分类，确保选中项可见；刷新还原时则保留用户手动折叠的状态。
        let hasSavedCollapse = true;
        try { hasSavedCollapse = localStorage.getItem(DPDB_COLLAPSED_KEY) !== null; } catch (err) { /* ignore */ }
        const shouldExpand = (options && options.expandAncestor) || !hasSavedCollapse;
        if (shouldExpand && dpdbCollapsed[found.group.id]) {
          dpdbCollapsed[found.group.id] = false;
          dpdbSaveCollapsed();
        }
        dpdbRememberLastCategory(dpdbActiveId);
        dpdbRerender();
        return true;
      },
      clearActiveCategory() {
        dpdbActiveId = null;
        dpdbRememberLastCategory(null);
        dpdbRerender();
      },
      deactivateCategory() {
        if (dpdbActiveId === null) return;
        dpdbActiveId = null;
        dpdbRerender();
      },
    };

    dpdbRerender();
  }

  if (els.templateBuilderProjectName) {
    els.templateBuilderProjectName.addEventListener('input', (event) => {
      state.templateBuilder.projectName = event.target.value;
      scheduleTemplateBuilderSave();
    });
  }
  if (els.templateBuilderBody) {
    els.templateBuilderBody.addEventListener('input', (event) => {
      const cell = event.target.closest('.template-builder-cell');
      if (!cell) return;
      const row = Number(cell.dataset.row);
      const col = Number(cell.dataset.col);
      if (!state.templateBuilder.rows[row] || !Number.isInteger(col)) return;
      state.templateBuilder.rows[row][col] = cell.value;
      scheduleTemplateBuilderSave();
    });
    els.templateBuilderBody.addEventListener('click', (event) => {
      const button = event.target.closest('[data-builder-action="delete-row"]');
      if (button) deleteTemplateBuilderRow(Number(button.dataset.row));
    });
  }
  if (els.templateBuilderAddRow) els.templateBuilderAddRow.addEventListener('click', addTemplateBuilderRow);
  if (els.templateBuilderReset) els.templateBuilderReset.addEventListener('click', resetTemplateBuilder);
  if (els.templateBuilderExport) els.templateBuilderExport.addEventListener('click', exportTemplateBuilderWorkbook);

  els.templatePrevBtn.addEventListener('click', () => { if (state.templatePage > 1) { state.templatePage -= 1; renderTemplateListPage(); } });
  els.templateNextBtn.addEventListener('click', () => {
    const totalPages = templateListEntryCount(state.templateItems);
    if (state.templatePage < totalPages) { state.templatePage += 1; renderTemplateListPage(); }
  });

  // Admin access follows the authenticated account email allowlist.

  if (els.templateRenameConfirmBtn) els.templateRenameConfirmBtn.addEventListener('click', submitTemplateRenameModal);
  if (els.templateRenameCancelBtn) els.templateRenameCancelBtn.addEventListener('click', closeTemplateRenameModal);
  if (els.templateRenameInput) els.templateRenameInput.addEventListener('keydown', (event) => {
    if (event.key === 'Enter') submitTemplateRenameModal();
    if (event.key === 'Escape') closeTemplateRenameModal();
  });
  if (els.templateRenameModal) els.templateRenameModal.addEventListener('click', (event) => {
    if (event.target === els.templateRenameModal) closeTemplateRenameModal();
  });

  if (els.clearHistoryBtn) els.clearHistoryBtn.addEventListener('click', () => { clearHistory(); });
  if (els.clearHistoryCacheBtn) els.clearHistoryCacheBtn.addEventListener('click', () => { clearHistory(); });
  if (els.historyList) {
    els.historyList.addEventListener('click', (event) => {
      const target = event.target.closest('button[data-action]');
      if (!target) return;
      const { action, id } = target.dataset;
      if (action === 'delete-history') deleteHistoryEntry(id);
      else if (action === 'restore-history') restoreHistoryWorkspace(id).catch((error) => {
        console.error(error);
        alert(error.message || '历史回溯失败，请稍后重试。');
      });
      else if (action === 'download-history') downloadHistoryEntryResults(id).catch((error) => {
        console.error(error);
        alert(error.message || '历史结果下载失败，请稍后重试。');
      });
    });
  }

  if (els.projectSelect) {
    els.projectSelect.addEventListener('change', (event) => { const id = event.target.value; if (id) useTemplate(id); });
  }

  // Download current template button (next to project select)
  if (els.downloadTemplateBtn) {
    els.downloadTemplateBtn.addEventListener('click', () => {
      if (!state.activeProject) { alert('请先选择一个项目。'); return; }
      downloadTemplate(state.activeProject.id);
    });
  }

  if (els.builtinTemplateDownloadLink) {
    els.builtinTemplateDownloadLink.addEventListener('click', (event) => {
      event.preventDefault();
      downloadBuiltinTemplateExample();
    });
  }

  // Dataset tabs (multi-group)
  if (els.datasetTabs) {
    els.datasetTabs.addEventListener('click', (event) => {
      const dlBtn = event.target.closest('[data-action="dl-dataset"]');
      if (dlBtn) { event.stopPropagation(); downloadDataset(dlBtn.dataset.id); return; }
      const tab = event.target.closest('[data-action="pick-dataset"]');
      if (tab) {
        setActiveDataset(tab.dataset.id);
        state.csvSearchKeyword = '';
        state.csvSearchMode = 'manual';
        state.csvMatchedCols = [];
        state.csvChartSelectedCols = [];
        if (els.csvColSearch) els.csvColSearch.value = '';
        clearChart();
        updateMatchInfoAndPicker();
        updateSummary();
        renderPreview();
      }
    });
  }

  // Per-project split preview tab switching
  if (els.processedSplitContainer) {
    els.processedSplitContainer.addEventListener('click', (event) => {
      const tab = event.target.closest('[data-action="pick-split-ds"]');
      if (!tab) return;
      const projectId = tab.dataset.projectId;
      const dsId = tab.dataset.dsId;
      if (!projectId || !dsId) return;
      state.projectActiveDsIds[projectId] = dsId;
      renderProcessedPreview();
    });
  }

  // Dataset selection panel: self-select preview / compare-group membership
  if (els.datasetSelectPanel) {
    els.datasetSelectPanel.addEventListener('change', (event) => {
      const cb = event.target.closest('input[type="checkbox"][data-action]');
      if (!cb) return;
      const dsId = cb.dataset.dsId;
      if (cb.dataset.action === 'toggle-preview') {
        togglePreviewSelect(dsId, cb.checked);
      }
    });
    els.datasetSelectPanel.addEventListener('click', (event) => {
      const btn = event.target.closest('button[data-action]');
      if (!btn) return;
      const action = btn.dataset.action;
      const processedDs = state.datasets.filter((d) => d.processedRows && d.processedRows.length);
      if (action === 'preview-all') {
        state.previewHiddenIds = new Set();
        renderProcessedPreview();
      } else if (action === 'preview-none') {
        state.previewHiddenIds = new Set(processedDs.map((d) => d.id));
        renderProcessedPreview();
      } else if (action === 'toggle-group-member') {
        toggleCompareGroupMembership(btn.dataset.dsId, btn.dataset.groupId);
      } else if (action === 'add-group') {
        addCompareGroup();
      } else if (action === 'compare-all') {
        replaceCompareSnapshotsWithAllProcessed();
        syncPreviewSectionVisibility();
      } else if (action === 'compare-none') {
        const group = getDefaultCompareGroup();
        group.snapshots = [];
        renderCompareArea();
        renderDatasetSelectPanel();
        syncPreviewSectionVisibility();
      }
    });
  }

  // Dataset switcher dropdown in preview sections (delegated)
  document.addEventListener('change', (event) => {
    if (!event.target.classList.contains('ds-switch-select')) return;
    const newId = event.target.value;
    if (!newId || newId === state.activeDatasetId) return;
    setActiveDataset(newId);
    state.csvSearchKeyword = '';
    state.csvSearchMode = 'manual';
    state.csvMatchedCols = [];
    state.csvChartSelectedCols = [];
    if (els.csvColSearch) els.csvColSearch.value = '';
    clearChart();
    updateMatchInfoAndPicker();
    updateSummary();
    renderPreview();
  });

  els.csvColSearchBtn.addEventListener('click', performColumnSearch);
  els.csvColResetBtn.addEventListener('click', resetColumnSearch);
  els.csvColSearch.addEventListener('keydown', (event) => { if (event.key === 'Enter') performColumnSearch(); });

  els.csvColCheckList.addEventListener('click', (event) => {
    const chip = event.target.closest('.col-chip');
    if (!chip) return;
    const c = parseInt(chip.dataset.col, 10);
    if (Number.isNaN(c)) return;
    const idx = state.csvChartSelectedCols.indexOf(c);
    if (idx >= 0) state.csvChartSelectedCols.splice(idx, 1);
    else state.csvChartSelectedCols.push(c);
    if (state.csvChartSelectedCols.length > 10) state.csvChartSelectedCols = state.csvChartSelectedCols.slice(-10);
    updateMatchInfoAndPicker();
  });

  els.generateChartBtn.addEventListener('click', generateChart);
  /* Auto-generate chart when chart type changes */
  const chartTypeEl = document.getElementById('chartType');
  if (chartTypeEl) chartTypeEl.addEventListener('change', generateChart);
  els.clearChartBtn.addEventListener('click', clearChart);
  els.chartResetBtn.addEventListener('click', resetCurrentChartZoom);

  // Metric selector toggle (电流/电压/功率)
  if (els.chartMetricSelector) {
    els.chartMetricSelector.addEventListener('click', (e) => {
      const btn = e.target.closest('.chart-metric-btn');
      if (!btn || btn.classList.contains('disabled-look')) return;
      const metric = btn.dataset.metric;
      if (!metric || metric === state.channelMetricType) return;
      state.channelMetricType = metric;
      // Update button active states
      els.chartMetricSelector.querySelectorAll('.chart-metric-btn').forEach((b) => b.classList.toggle('active', b.dataset.metric === metric));
      // Re-select columns based on new metric and regenerate chart
      const preferredCols = state.channelMetricCols[metric] || [];
      state.csvChartSelectedCols = preferredCols.slice(0, 6);
      updateMatchInfoAndPicker();
      if (preferredCols.length) {
        generateChart();
      } else {
        showChartPlaceholder(
          `未找到${METRIC_LABELS[metric]}数据`,
          `当前通道没有匹配到${METRIC_LABELS[metric]}列。可切换到其他指标继续查看。`
        );
      }
    });
  }

  els.processedApplyFilter.addEventListener('click', () => {
    applyProcessedColumnExpression(els.processedColRange.value);
  });
  els.processedShowAllBtn.addEventListener('click', () => {
    els.processedColRange.value = '';
    const maxCols = getColCount(state.processedRows.map((r) => r.map((v) => (v === undefined || v === null) ? '' : v)));
    state.processedColIndices = Array.from({ length: Math.max(maxCols, 1) }, (_, i) => i);
    renderProcessedPreview();
  });
  if (els.processedRestoreDefaultBtn) els.processedRestoreDefaultBtn.addEventListener('click', restoreDefaultProcessedColumns);
  if (els.processedSetDefaultBtn) els.processedSetDefaultBtn.addEventListener('click', saveDefaultProcessedColumns);

  // Compare
  els.processedAddCompareBtn.addEventListener('click', snapshotCurrentProcessed);
  if (els.compareAllBtn) els.compareAllBtn.addEventListener('click', snapshotAllProcessed);
  if (els.addCompareGroupBtn) els.addCompareGroupBtn.addEventListener('click', addCompareGroup);
  els.compareGroupsContainer.addEventListener('click', (event) => {
    const commonApplyBtn = event.target.closest('[data-action="cmp-common-apply"]');
    if (commonApplyBtn) { applyCompareCommonColExpr(); return; }
    const commonDefaultBtn = event.target.closest('[data-action="cmp-common-default"]');
    if (commonDefaultBtn) { state.compareCommonColIndices = null; renderCompareArea(); return; }
    const commonAllBtn = event.target.closest('[data-action="cmp-common-all"]');
    if (commonAllBtn) {
      state.compareCommonColIndices = Array.from({ length: COMPARE_COMMON_END }, (_, i) => i);
      renderCompareArea();
      return;
    }

    const projApplyBtn = event.target.closest('[data-action="cmp-project-apply"]');
    if (projApplyBtn) {
      applyProjectCommonColExpr(projApplyBtn.dataset.projectId);
      return;
    }
    const projDefaultBtn = event.target.closest('[data-action="cmp-project-default"]');
    if (projDefaultBtn) {
      const key = getProjectKey(projDefaultBtn.dataset.projectId);
      state.compareCommonColIndicesByProject[key] = null;
      renderCompareArea();
      return;
    }
    const projAllBtn = event.target.closest('[data-action="cmp-project-all"]');
    if (projAllBtn) {
      const key = getProjectKey(projAllBtn.dataset.projectId);
      state.compareCommonColIndicesByProject[key] = getProjectAvailableCommonCols(key);
      renderCompareArea();
      return;
    }
    const projResetBtn = event.target.closest('[data-action="cmp-project-reset-global"]');
    if (projResetBtn) {
      const key = getProjectKey(projResetBtn.dataset.projectId);
      if (state.compareCommonColIndicesByProject && Object.prototype.hasOwnProperty.call(state.compareCommonColIndicesByProject, key)) {
        delete state.compareCommonColIndicesByProject[key];
      }
      renderCompareArea();
      return;
    }

    const groupEl = event.target.closest('[data-group-id]');
    const groupId = groupEl ? groupEl.dataset.groupId : null;
    const crossCell = event.target.closest('[data-action="cross-select"]');
    if (crossCell) { toggleCrossProjectChannelSelection(crossCell.dataset.groupId || groupId, crossCell.dataset.snapId, crossCell.dataset.projectId, crossCell.dataset.channel, crossCell.dataset.colIndex); return; }
    const crossGenBtn = event.target.closest('[data-action="cross-generate"]');
    if (crossGenBtn) { generateCrossProjectChannelChart(crossGenBtn.dataset.groupId || groupId); return; }
    const crossClearBtn = event.target.closest('[data-action="cross-clear"]');
    if (crossClearBtn) { clearCrossProjectChannelSelection(crossClearBtn.dataset.groupId || groupId); renderCompareArea(); return; }
    const crossCloseBtn = event.target.closest('[data-action="cross-close"]');
    if (crossCloseBtn) { closeCrossProjectChannelChart(crossCloseBtn.dataset.groupId || groupId); return; }
    // Cross-project metric toggle
    const crossMetricBtn = event.target.closest('[data-cross-metric]');
    if (crossMetricBtn) {
      const gId = crossMetricBtn.dataset.groupId || groupId;
      const newMetric = crossMetricBtn.dataset.crossMetric;
      if (newMetric && newMetric !== (state.crossProjectMetricType[gId] || METRIC_CURRENT)) {
        state.crossProjectMetricType[gId] = newMetric;
        // Re-render chart shell to update title/meta and regenerate chart
        const panel = els.compareGroupsContainer.querySelector(`[data-cross-chart-panel="${CSS.escape(gId)}"]`);
        if (panel && !panel.classList.contains('hidden')) {
          // Update metric button UI
          panel.querySelectorAll('.chart-metric-btn[data-cross-metric]').forEach((b) => b.classList.toggle('active', b.dataset.crossMetric === newMetric));
          // Update meta text
          const metaEl = panel.querySelector('.cp-chart-meta');
          if (metaEl) metaEl.textContent = `X = 时间/第一列，最多绘制 ${CHART_MAX_POINTS} 点/文件；Y = ${METRIC_LABELS[newMetric]} (${METRIC_UNITS[newMetric]})`;
          generateCrossProjectChannelChart(gId);
        }
      }
      return;
    }
    const overlayCell = event.target.closest('[data-action="chart-overlay"]');
    if (overlayCell) { compareChannelWaveformsAcrossSnapshots(overlayCell.dataset.channel, groupId); return; }
    const chartCell = event.target.closest('[data-action="chart-channel"]');
    if (chartCell) { handleCompareChartClick(chartCell.dataset.snapid, chartCell.dataset.channel); return; }
    const removeBtn = event.target.closest('[data-action="remove-snap"]');
    if (removeBtn) { removeSnapshot(removeBtn.dataset.id); return; }
    const clearBtn = event.target.closest('[data-action="group-clear"]');
    if (clearBtn) { clearCompareGroup(clearBtn.dataset.groupId); return; }
    const removeGroupBtn = event.target.closest('[data-action="group-remove"]');
    if (removeGroupBtn) { removeCompareGroup(removeGroupBtn.dataset.groupId); return; }
    const renameEl = event.target.closest('[data-action="rename-group"]');
    if (renameEl) { renameCompareGroup(renameEl.dataset.groupId); return; }
  });
  els.compareGroupsContainer.addEventListener('keydown', (event) => {
    if (event.key === 'Enter' && event.target.id === 'cmpCommonColRange') {
      event.preventDefault();
      applyCompareCommonColExpr();
    } else if (event.key === 'Enter' && event.target.dataset && event.target.dataset.role === 'cmp-project-input') {
      event.preventDefault();
      applyProjectCommonColExpr(event.target.dataset.projectId);
    }
  });
  els.compareGroupsContainer.addEventListener('change', (event) => {
    const hl = event.target.closest('input[data-action="group-highlight"]');
    if (hl) {
      const group = getCompareGroup(hl.dataset.groupId);
      if (group) { group.highlightDiff = !!hl.checked; renderCompareArea(); }
    }
  });

  document.body.addEventListener('click', (event) => {
    const closeBtn = event.target.closest('[data-role="htt-close"]');
    if (closeBtn) { hideHeaderTooltip(); return; }
    const anchor = event.target.closest('.th-truncate');
    if (anchor) { event.stopPropagation(); showHeaderTooltip(anchor); return; }
    if (!event.target.closest('#headerTooltip')) hideHeaderTooltip();
  });
  window.addEventListener('scroll', hideHeaderTooltip, true);
  window.addEventListener('resize', () => {
    hideHeaderTooltip();
    applyStickyColumns(document);
  });
}

registerChartZoomPlugin();
window.addEventListener('pageshow', (event) => {
  if (event.persisted) window.location.reload();
});
bindEvents();
initFeatureRouter();
window.__QEP_APP_READY__ = true;
clearTransientCaches();
setAdminMode(false);
updateMatchInfoAndPicker();
updateSummary();
renderDataExportWorkflow();
renderPreview();
renderHistory();

window.addEventListener('power-auth-change', async (event) => {
  const detail = event.detail || {};
  state.serverUser = detail.user
    ? { username: detail.user.email, email: detail.user.email, id: detail.user.id }
    : (detail.guest
      ? { username: 'guest', email: '', id: '' }
      : (detail.standaloneAdmin ? { username: 'standalone-admin', email: '', id: 'standalone-admin' } : null));
  setAdminMode(Boolean(detail.isAdmin));

  if (detail.guest || detail.standaloneAdmin) {
    state.templateItems = [];
    state.historyItems = [];
    state.activeProject = null;
    state.datasets.forEach((dataset) => {
      dataset.projectId = null;
      dataset.projectName = '';
    });
    try {
      await refreshTemplateList();
      if (state.templateItems.length) await useTemplate(GUEST_TEMPLATE_ID);
    } catch (error) {
      console.warn('Guest template bootstrap failed', error);
    }
    renderHistory();
    return;
  }

  if (!detail.user) {
    state.templateItems = [];
    state.historyItems = [];
    state.activeProject = null;
    renderHistory();
    refreshProjectSelect([]);
    refreshDataExportTemplateSelect([]);
    closeSidebarOverlay();
    return;
  }
  try {
    await Promise.all([refreshTemplateList(), loadHistoryFromCloud()]);
  } catch (error) {
    console.warn('Supabase data bootstrap failed', error);
  }
});
