'use strict';

/**
 * Kumpulkan anchor scope workspace yang diizinkan dari Script Properties + config.
 * Dipakai validasi scope agar endpoint yang menerima folderId/fileId mentah dari
 * client tidak bisa dipakai mengakses item DI LUAR ruang kerja (cegah IDOR) — penting
 * terutama saat executeAs=USER_DEPLOYING (script jalan sebagai pemilik, bisa baca
 * semua file pemilik). Folder kegiatan/sub-kegiatan dari config aktif ikut menjadi
 * anchor tepercaya karena Google Drive kadang tidak mengembalikan `parents` untuk
 * leaf folder yang tetap terlihat di listing parent.
 * @param {*} [year]
 * @return {Object<string,boolean>} himpunan ID root (key = folderId)
 */
function _collectWorkspaceRootIds_(year) {
  /** @type {Record<string, boolean>} */
  const roots = {};
  const add = function (id) {
    const c = cleanId_(id);
    if (c) roots[c] = true;
  };
  try {
    const s = ConfigService.getSettings();
    add(s.workspaceRootFolderId);
    add(s.referenceRootFolderId);
    add(s.systemFolderParentId);
    add(s.configFolderId);
    if (!year) year = s.currentYear;
  } catch (e) {
    console.warn('_collectWorkspaceRootIds_ settings gagal: ' + e.message);
  }
  try {
    const cfg = CacheHelper.getConfig(year);
    (cfg.years || []).forEach(function (y) {
      add(y.root_folder_id);
      add(y.reference_root_folder_id);
      add(y.daftar_arsip_folder_id);
      add(y.spreadsheet_year_folder_id);
      add(y.persuratan_year_folder_id);
      add(y.inbox_folder_id);
      add(y.template_folder_id);
    });
    (cfg.activities || []).forEach(function (activity) {
      add(activity.target_folder_id);
      add(activity.laci_folder_id);
    });
    (cfg.subActivities || []).forEach(function (subActivity) {
      add(subActivity.folder_id);
      add(subActivity.parent_folder_id);
    });
  } catch (e) {
    console.warn('_collectWorkspaceRootIds_ config gagal: ' + e.message);
  }
  return roots;
}

/**
 * Resolve direct parent IDs for a Drive item via Drive API with DriveApp fallback.
 * @param {string} nodeId
 * @return {string[]}
 */
function _getDriveParentIds_(nodeId) {
  let parents = [];
  try {
    const meta = Drive.Files.get(nodeId, { fields: 'parents', supportsAllDrives: true });
    parents = meta.parents || [];
  } catch (e) {
    console.warn('_getDriveParentIds_ Drive.Files.get gagal untuk ' + nodeId + ': ' + e.message);
    parents = [];
  }
  if (!parents || !parents.length) {
    try {
      const file = DriveApp.getFileById(nodeId);
      const pIter = file.getParents();
      while (pIter.hasNext()) parents.push(pIter.next().getId());
    } catch (err2) {
      try {
        const folder = DriveApp.getFolderById(nodeId);
        const pIter = folder.getParents();
        while (pIter.hasNext()) parents.push(pIter.next().getId());
      } catch (err3) {
        console.warn('_getDriveParentIds_ DriveApp fallback gagal untuk ' + nodeId + ': ' + err3.message);
      }
    }
  }
  return parents;
}

/**
 * Cek apakah `id` atau salah satu ancestornya (sampai kedalaman maxDepth) ada dalam
 * himpunan root yang diizinkan. Pakai Drive.Files.get(fields:parents) — satu REST call
 * per node, lebih murah dari DriveApp.getParents().
 * @param {string} id
 * @param {Object<string,boolean>} roots
 * @param {number} maxDepth
 * @return {boolean}
 */
function _isWithinRoots_(id, roots, maxDepth) {
  if (!id || !roots) return false;
  if (roots[id]) return true;
  const visited = {};
  let frontier = [id];
  let depth = 0;
  while (frontier.length && depth <= maxDepth) {
    const next = [];
    for (let i = 0; i < frontier.length; i++) {
      const nodeId = frontier[i];
      if (roots[nodeId]) return true;
      if (visited[nodeId]) continue;
      visited[nodeId] = true;
      const parents = _getDriveParentIds_(nodeId);
      for (let j = 0; j < parents.length; j++) {
        const pId = cleanId_(parents[j]);
        if (!pId) continue;
        if (roots[pId]) return true;
        if (!visited[pId]) next.push(pId);
      }
    }
    frontier = next;
    depth++;
  }
  return false;
}

/**
 * Pastikan item Drive (folder/file) berada DI DALAM ruang kerja sebelum dioperasikan.
 * Fail-closed untuk item yang ada root-nya tapi tak ketemu (lempar Akses ditolak).
 * Bila TIDAK ada root yang bisa ditentukan sama sekali (workspace belum dikonfigurasi
 * penuh), scope-check dilewati dengan peringatan agar aplikasi tidak mati total —
 * ancaman terbatas (hanya user kantor terautentikasi).
 * @param {string} itemId
 * @param {*} [year]
 * @param {string[]} [allowedRootIds] override root (mis. khusus Inbox)
 */
function requireWithinWorkspace_(itemId, year, allowedRootIds) {
  const id = cleanId_(itemId);
  if (!id) throw accessDeniedError_('WORKSPACE_ITEM_ID', 'Akses ditolak. ID item tidak valid.');
  let roots;
  if (allowedRootIds && allowedRootIds.length) {
    roots = {};
    allowedRootIds.forEach(function (r) {
      const c = cleanId_(r);
      if (c) roots[c] = true;
    });
    if (_isWithinRoots_(id, roots, 12)) return;
    throw accessDeniedError_('WORKSPACE_SCOPE', 'Akses ditolak. Item berada di luar ruang kerja.');
  }

  // Cek registrasi log arsip: bila item merupakan final_file_id atau source_file_id
  // yang tersimpan dalam config_archive_log workspace, item dipastikan sah milik workspace.
  try {
    const log = ConfigRepository.getArchiveLogByFileId(id) || ConfigRepository.getArchiveLog(id);
    if (log && (log.final_file_id === id || log.source_file_id === id || log.archive_id === id)) {
      return;
    }
  } catch (e) {
    console.warn('requireWithinWorkspace_ log lookup gagal: ' + e.message);
  }

  roots = _collectWorkspaceRootIds_(year);
  if (!Object.keys(roots).length) {
    // Fail-CLOSED bila workspace SUDAH terkonfigurasi tapi root tak terkumpul (mis. config
    // sengaja dirusak agar scope-check dilewati). Skip hanya saat benar-benar pra-init.
    let configured = false;
    try {
      configured = !!ConfigService.getSettings().configSpreadsheetId;
    } catch (e) {
      console.warn('requireWithinWorkspace_ settings check gagal: ' + e.message);
      configured = false;
    }
    if (configured) throw accessDeniedError_('WORKSPACE_ROOTS', 'Akses ditolak. Ruang kerja tidak dapat diverifikasi.');
    console.warn('requireWithinWorkspace_: pra-init, scope-check dilewati untuk ' + id);
    return;
  }
  if (!_isWithinRoots_(id, roots, 12)) {
    throw accessDeniedError_('WORKSPACE_SCOPE', 'Akses ditolak. Item berada di luar ruang kerja.');
  }
}

/**
 * File sumber arsip boleh berasal dari luar workspace. Endpoint hanya memerlukan
 * file yang valid dan dapat dibaca oleh akun deployer; folder tujuan dan file final
 * tetap wajib lolos requireWithinWorkspace_.
 * @param {string} itemId
 * @return {GoogleAppsScript.Drive.File}
 */
function requireReadableArchiveSource_(itemId) {
  const id = cleanId_(itemId);
  if (!id) throw accessDeniedError_('ARCHIVE_SOURCE_ID', 'File sumber tidak valid.');
  try {
    const file = DriveApp.getFileById(id);
    file.getName();
    return file;
  } catch (error) {
    throw accessDeniedError_('ARCHIVE_SOURCE_ACCESS', 'File sumber tidak dapat dibaca oleh aplikasi.');
  }
}

/**
 * Resolve verified template workspace root folder ID for a given year.
 * @param {*} [year]
 * @return {{year: number, rootId: string}}
 */
function getTemplateWorkspaceRootId_(year) {
  const activeYear = Validator.requireYear(year || ConfigService.getSettings().currentYear || DEFAULT_YEAR);
  const config = CacheHelper.getConfig(activeYear);
  const yearConfig = ConfigService.getYearConfig(config, activeYear);
  const rootId = cleanId_(yearConfig && yearConfig.template_folder_id);
  if (!rootId) throw accessDeniedError_('TEMPLATE_ROOT', 'Akses ditolak. Folder template tidak dapat diverifikasi.');
  return { year: activeYear, rootId: rootId };
}

/**
 * Ensure an item resides within the template workspace folder for the year.
 * @param {string} itemId
 * @param {*} [year]
 * @return {{year: number, rootId: string}}
 */
function requireWithinTemplateWorkspace_(itemId, year) {
  const scope = getTemplateWorkspaceRootId_(year);
  requireWithinWorkspace_(itemId, scope.year, [scope.rootId]);
  return scope;
}
