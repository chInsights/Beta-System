const FIREBASE_CONFIG = {
  apiKey: "AIzaSyD8xIc7gLsG_u2E4GjZ1a9lA2_zUsvbs04",
  authDomain: "pcp-mtg-fab.firebaseapp.com",
  projectId: "pcp-mtg-fab",
  storageBucket: "pcp-mtg-fab.firebasestorage.app",
  messagingSenderId: "749171419070",
  appId: "1:749171419070:web:a0c92919c443f5c1f1fbef"
};

const FIRESTORE_COLLECTION = "pcp-escolha";
const FIRESTORE_CHUNK_SIZE = 500;
const FIRESTORE_OBS_DOC = "observacoes_manuais";

let db = null;
let unsubscribePlano = null;
let unsubscribeSap = null;
let unsubscribeObs = null;
let ultimoSapMeta = null;

function setCloudBadge(estado, texto) {
  const badge = document.getElementById("cloudBadge");
  if (!badge) return;
  badge.className = `cloud-badge ${estado}`;
  badge.textContent = texto;
}

function getAgoraBR() {
  return new Date().toLocaleString("pt-BR", { dateStyle: "short", timeStyle: "short" });
}

async function salvarPlanoNoFirestore(fileName, sheetName, rows) {
  if (!db) return false;
  const metaEl = document.getElementById("planoCloudMeta");
  setCloudBadge("syncing", "🔄 Salvando na nuvem...");

  try {
    const totalChunks = Math.ceil(rows.length / FIRESTORE_CHUNK_SIZE) || 1;
    const updatedAt = getAgoraBR();

    for (let c = 0; c < totalChunks; c++) {
      const slice = rows.slice(c * FIRESTORE_CHUNK_SIZE, (c + 1) * FIRESTORE_CHUNK_SIZE);
      await db.collection(FIRESTORE_COLLECTION).doc(`plano_chunk_${c}`).set({ rows: slice });
    }

    await db.collection(FIRESTORE_COLLECTION).doc("plano_meta").set({
      fileName,
      sheetName,
      updatedAt,
      totalRows: rows.length,
      totalChunks
    });

    setCloudBadge("online", "☁️ Nuvem Sincronizada");
    if (metaEl) metaEl.textContent = `☁️ Salvo na nuvem em ${updatedAt}`;
    return true;
  } catch (err) {
    console.warn("Erro ao salvar plano no Firestore:", err);
    setCloudBadge("offline", "⚠️ Modo Local (sem permissão nuvem)");
    if (metaEl) metaEl.textContent = `Carregado localmente (${rows.length} itens)`;
    return false;
  }
}

async function salvarSapNoFirestore(fileName, entriesArr) {
  if (!db) return false;
  const metaEl = document.getElementById("sapCloudMeta");
  setCloudBadge("syncing", "🔄 Salvando COOIS...");

  try {
    const totalChunks = Math.ceil(entriesArr.length / FIRESTORE_CHUNK_SIZE) || 1;
    const updatedAt = getAgoraBR();

    for (let c = 0; c < totalChunks; c++) {
      const slice = entriesArr.slice(c * FIRESTORE_CHUNK_SIZE, (c + 1) * FIRESTORE_CHUNK_SIZE);
      await db.collection(FIRESTORE_COLLECTION).doc(`sap_chunk_${c}`).set({ entries: slice });
    }

    await db.collection(FIRESTORE_COLLECTION).doc("sap_meta").set({
      fileName,
      updatedAt,
      totalEntries: entriesArr.length,
      totalChunks
    });

    setCloudBadge("online", "☁️ Nuvem Sincronizada");
    if (metaEl) metaEl.textContent = `☁️ COOIS salvo na nuvem em ${updatedAt}`;
    return true;
  } catch (err) {
    console.warn("Erro ao salvar COOIS no Firestore:", err);
    setCloudBadge("offline", "⚠️ Modo Local (sem permissão nuvem)");
    if (metaEl) metaEl.textContent = `Carregado localmente (${entriesArr.length} registros)`;
    return false;
  }
}

async function salvarObservacaoManualNoFirestore(chaveLinha, textoObs) {
  if (!db || !chaveLinha) return false;
  try {
    await db.collection(FIRESTORE_COLLECTION).doc(FIRESTORE_OBS_DOC).set(
      {
        notas: { [chaveLinha]: String(textoObs || "").trim() },
        updatedAt: getAgoraBR()
      },
      { merge: true }
    );
    return true;
  } catch (err) {
    console.warn("Erro ao salvar observação manual no Firestore:", err);
    return false;
  }
}

function iniciarEscutaObservacoesFirestore(onObsAtualizadas) {
  if (!db) return;
  if (unsubscribeObs) unsubscribeObs();

  unsubscribeObs = db.collection(FIRESTORE_COLLECTION).doc(FIRESTORE_OBS_DOC)
    .onSnapshot((snap) => {
      const data = snap.exists ? (snap.data() || {}) : {};
      const notas = data.notas || {};
      if (typeof onObsAtualizadas === "function") {
        onObsAtualizadas(notas);
      }
    }, (err) => {
      console.warn("Erro no listener de observações manuais:", err);
    });
}

async function buscarChunksPlano(meta) {
  let allRows = [];
  const totalChunks = Number(meta.totalChunks || 1);
  for (let c = 0; c < totalChunks; c++) {
    const snap = await db.collection(FIRESTORE_COLLECTION).doc(`plano_chunk_${c}`).get();
    if (snap.exists) {
      allRows = allRows.concat(snap.data().rows || []);
    }
  }
  return allRows;
}

async function buscarChunksSap(sapMeta, planSkusSet, hasPlanLoaded) {
  const byOrder = new Map();
  const byMaterial = new Map();
  let totalEntries = 0;

  const totalChunks = Number(sapMeta.totalChunks || 1);
  for (let c = 0; c < totalChunks; c++) {
    const snap = await db.collection(FIRESTORE_COLLECTION).doc(`sap_chunk_${c}`).get();
    if (!snap.exists) continue;
    const arr = snap.data().entries || [];
    arr.forEach((item) => {
      if (!item) return;
      const normItem = {
        ordem: String(item.ordem || "").trim(),
        material: String(item.material || "").trim(),
        descricao: String(item.descricao || "").trim(),
        qtdBoa: typeof parseNumber === "function" ? parseNumber(item.qtdBoa) : Number(item.qtdBoa || 0),
        um: String(item.um || "").trim().toUpperCase()
      };
      if (hasPlanLoaded && normItem.material && !planSkusSet.has(normItem.material)) return;
      totalEntries++;
      if (normItem.ordem) {
        if (!byOrder.has(normItem.ordem)) byOrder.set(normItem.ordem, []);
        byOrder.get(normItem.ordem).push(normItem);
      }
      if (normItem.material) {
        if (!byMaterial.has(normItem.material)) byMaterial.set(normItem.material, []);
        byMaterial.get(normItem.material).push(normItem);
      }
    });
  }

  return { byOrder, byMaterial, totalEntries };
}

function iniciarEscutaFirestore({ onPlanoAtualizado, onSapAtualizado }) {
  if (typeof firebase === "undefined") {
    setCloudBadge("offline", "⚠️ Modo Local");
    return;
  }

  try {
    if (!firebase.apps.length) {
      firebase.initializeApp(FIREBASE_CONFIG);
    }
    db = firebase.firestore();
    setCloudBadge("online", "☁️ Nuvem Conectada");

    if (unsubscribePlano) unsubscribePlano();
    if (unsubscribeSap) unsubscribeSap();

    unsubscribePlano = db.collection(FIRESTORE_COLLECTION).doc("plano_meta")
      .onSnapshot(async (metaSnap) => {
        setCloudBadge("syncing", "🔄 Sincronizando plano...");
        if (metaSnap.exists) {
          const meta = metaSnap.data();
          const rows = await buscarChunksPlano(meta);
          if (typeof onPlanoAtualizado === "function") {
            await onPlanoAtualizado(meta, rows);
          }
          if (ultimoSapMeta && typeof onSapAtualizado === "function") {
            const skus = new Set((rows || []).map(r => String(r.sku || "").trim()).filter(Boolean));
            const sapDados = await buscarChunksSap(ultimoSapMeta, skus, rows && rows.length > 0);
            await onSapAtualizado(ultimoSapMeta, sapDados);
          }
        } else {
          const metaEl = document.getElementById("planoCloudMeta");
          if (metaEl) metaEl.textContent = "Conectado em pcp-escolha • Aguardando dados";
        }
        setCloudBadge("online", "☁️ Nuvem Sincronizada");
      }, (err) => {
        console.warn("Erro no listener plano_meta:", err);
        setCloudBadge("offline", "⚠️ Modo Local");
      });

    unsubscribeSap = db.collection(FIRESTORE_COLLECTION).doc("sap_meta")
      .onSnapshot(async (sapMetaSnap) => {
        if (!sapMetaSnap.exists) return;
        ultimoSapMeta = sapMetaSnap.data();
        setCloudBadge("syncing", "🔄 Sincronizando COOIS...");
        const rowsAtuais = typeof rawRows !== "undefined" ? rawRows : [];
        const skus = new Set(rowsAtuais.map(r => String(r.sku || "").trim()).filter(Boolean));
        const sapDados = await buscarChunksSap(ultimoSapMeta, skus, rowsAtuais.length > 0);
        if (typeof onSapAtualizado === "function") {
          await onSapAtualizado(ultimoSapMeta, sapDados);
        }
        setCloudBadge("online", "☁️ Nuvem Sincronizada");
      }, (err) => {
        console.warn("Erro no listener sap_meta:", err);
      });
  } catch (err) {
    console.warn("Falha ao inicializar Firestore:", err);
    setCloudBadge("offline", "⚠️ Modo Local");
  }
}

window.FirebaseSync = {
  collectionName: FIRESTORE_COLLECTION,
  salvarPlanoNoFirestore,
  salvarSapNoFirestore,
  iniciarEscutaFirestore,
  salvarObservacaoManualNoFirestore,
  iniciarEscutaObservacoesFirestore
};