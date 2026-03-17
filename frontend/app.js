/* XERFI Rebranding Tool — Frontend logic */

const dropZone   = document.getElementById('drop-zone');
const fileInput  = document.getElementById('file-input');
const fileInfo   = document.getElementById('file-info');
const fileName   = document.getElementById('file-name');
const fileSize   = document.getElementById('file-size');
const progressWrap  = document.getElementById('progress-wrap');
const progressFill  = document.getElementById('progress-fill');
const progressLabel = document.getElementById('progress-label');
const btnRebrand    = document.getElementById('btn-rebrand');
const rebrandStatus = document.getElementById('rebrand-status');
const btnMasterdeck    = document.getElementById('btn-masterdeck');
const masterdeckStatus = document.getElementById('masterdeck-status');
const toast = document.getElementById('toast');

let selectedFile = null;
let toastTimer   = null;

// ----------------------------------------------------------------
// Toast
// ----------------------------------------------------------------
function showToast(message, type = 'info') {
  clearTimeout(toastTimer);
  toast.textContent = message;
  toast.className   = `toast ${type}`;
  toast.classList.remove('hidden');
  toastTimer = setTimeout(() => toast.classList.add('hidden'), 4500);
}

// ----------------------------------------------------------------
// Status message inside a card
// ----------------------------------------------------------------
function showStatus(el, message, type) {
  el.textContent = message;
  el.className   = `status-msg ${type}`;
  el.classList.remove('hidden');
}

function hideStatus(el) {
  el.classList.add('hidden');
}

// ----------------------------------------------------------------
// File selection
// ----------------------------------------------------------------
function formatBytes(bytes) {
  if (bytes < 1024) return bytes + ' o';
  if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + ' Ko';
  return (bytes / (1024 * 1024)).toFixed(1) + ' Mo';
}

function setFile(file) {
  if (!file.name.toLowerCase().endsWith('.pptx')) {
    showToast('Seuls les fichiers .pptx sont acceptés.', 'error');
    return;
  }
  if (file.size > 50 * 1024 * 1024) {
    showToast('Fichier trop volumineux (max 50 Mo).', 'error');
    return;
  }
  selectedFile = file;
  fileName.textContent = file.name;
  fileSize.textContent = formatBytes(file.size);
  fileInfo.classList.remove('hidden');
  btnRebrand.disabled = false;
  hideStatus(rebrandStatus);
  progressWrap.classList.add('hidden');
  progressFill.style.width = '0%';
}

// Click to browse
dropZone.addEventListener('click', () => fileInput.click());
dropZone.addEventListener('keydown', (e) => {
  if (e.key === 'Enter' || e.key === ' ') fileInput.click();
});

fileInput.addEventListener('change', () => {
  if (fileInput.files[0]) setFile(fileInput.files[0]);
});

// Drag & drop
dropZone.addEventListener('dragover', (e) => {
  e.preventDefault();
  dropZone.classList.add('drag-over');
});
dropZone.addEventListener('dragleave', () => {
  dropZone.classList.remove('drag-over');
});
dropZone.addEventListener('drop', (e) => {
  e.preventDefault();
  dropZone.classList.remove('drag-over');
  const file = e.dataTransfer.files[0];
  if (file) setFile(file);
});

// ----------------------------------------------------------------
// Rebrand upload
// ----------------------------------------------------------------
btnRebrand.addEventListener('click', () => {
  if (!selectedFile) return;

  const formData = new FormData();
  formData.append('file', selectedFile);

  btnRebrand.disabled = true;
  btnRebrand.textContent = 'En cours…';
  progressWrap.classList.remove('hidden');
  progressFill.style.width = '0%';
  progressLabel.textContent = 'Envoi du fichier…';
  hideStatus(rebrandStatus);

  const xhr = new XMLHttpRequest();
  xhr.open('POST', '/rebrand');
  xhr.responseType = 'blob';

  xhr.upload.addEventListener('progress', (e) => {
    if (e.lengthComputable) {
      const pct = Math.round((e.loaded / e.total) * 80); // 80% for upload
      progressFill.style.width = pct + '%';
      progressLabel.textContent = `Envoi… ${pct}%`;
    }
  });

  xhr.addEventListener('load', () => {
    progressFill.style.width = '100%';
    progressLabel.textContent = 'Terminé';

    if (xhr.status === 200) {
      const contentDisposition = xhr.getResponseHeader('Content-Disposition') || '';
      const match = contentDisposition.match(/filename="?([^";\n]+)"?/);
      const outName = match ? match[1] : selectedFile.name.replace('.pptx', '_xerfi.pptx');

      const url = URL.createObjectURL(xhr.response);
      const a   = document.createElement('a');
      a.href     = url;
      a.download = outName;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);

      showStatus(rebrandStatus, '✓ Rebranding effectué — téléchargement en cours.', 'success');
      showToast('Rebranding terminé !', 'success');
    } else {
      let detail = `Erreur ${xhr.status}`;
      try {
        const reader = new FileReader();
        reader.onload = () => {
          try {
            const json = JSON.parse(reader.result);
            showStatus(rebrandStatus, `✗ ${json.detail || detail}`, 'error');
          } catch {
            showStatus(rebrandStatus, `✗ ${detail}`, 'error');
          }
        };
        reader.readAsText(xhr.response);
      } catch {
        showStatus(rebrandStatus, `✗ ${detail}`, 'error');
      }
      showToast(`Erreur lors du rebranding (${xhr.status})`, 'error');
    }

    btnRebrand.disabled = false;
    btnRebrand.textContent = 'Rebrand →';
  });

  xhr.addEventListener('error', () => {
    showStatus(rebrandStatus, '✗ Connexion impossible.', 'error');
    showToast('Erreur réseau', 'error');
    btnRebrand.disabled = false;
    btnRebrand.textContent = 'Rebrand →';
    progressWrap.classList.add('hidden');
  });

  xhr.send(formData);
});

// ----------------------------------------------------------------
// Masterdeck download
// ----------------------------------------------------------------
btnMasterdeck.addEventListener('click', async () => {
  btnMasterdeck.disabled  = true;
  btnMasterdeck.textContent = 'Génération…';
  hideStatus(masterdeckStatus);

  try {
    const resp = await fetch('/masterdeck');
    if (!resp.ok) {
      const json = await resp.json().catch(() => ({}));
      throw new Error(json.detail || `Erreur ${resp.status}`);
    }

    const blob = await resp.blob();
    const url  = URL.createObjectURL(blob);
    const a    = document.createElement('a');
    a.href     = url;
    a.download = 'XERFI_Masterdeck.pptx';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);

    showStatus(masterdeckStatus, '✓ Masterdeck généré — téléchargement en cours.', 'success');
    showToast('Masterdeck téléchargé !', 'success');
  } catch (e) {
    showStatus(masterdeckStatus, `✗ ${e.message}`, 'error');
    showToast('Erreur lors de la génération', 'error');
  } finally {
    btnMasterdeck.disabled  = false;
    btnMasterdeck.textContent = 'Générer le masterdeck →';
  }
});
