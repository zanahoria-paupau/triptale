/* TripTale: diario de fotos, una por lugar completado. Se guarda en IndexedDB, solo en este dispositivo.
   Expone window.TripTaleDiario. */
(function () {
  'use strict';

  const MAX_SIDE = 1600;
  const MAX_BYTES = 30 * 1024 * 1024;
  let opening;

  const asPromise = (request) => new Promise((resolve, reject) => {
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });

  function open() {
    opening ||= new Promise((resolve, reject) => {
      const request = indexedDB.open('triptale-diario', 1);
      request.onupgradeneeded = () => request.result.createObjectStore('fotos', { keyPath: ['trip', 'event'] });
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    }).catch((error) => { opening = null; throw error; });
    return opening;
  }

  const store = async (mode) => (await open()).transaction('fotos', mode).objectStore('fotos');
  const range = (trip) => IDBKeyRange.bound([trip], [trip, []]);

  // Reduce la foto. Al redibujarla también se pierden sus metadatos, incluida la ubicación GPS
  async function shrink(file) {
    if (file.size > MAX_BYTES) throw new Error('La foto pesa más de 30 MB.');
    let bitmap;
    try {
      bitmap = await createImageBitmap(file, { imageOrientation: 'from-image' });
    } catch {
      throw new Error('Este navegador no puede abrir esa foto. Prueba con JPG o PNG.');
    }
    const scale = Math.min(1, MAX_SIDE / Math.max(bitmap.width, bitmap.height));
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round(bitmap.width * scale));
    canvas.height = Math.max(1, Math.round(bitmap.height * scale));
    canvas.getContext('2d').drawImage(bitmap, 0, 0, canvas.width, canvas.height);
    bitmap.close();
    const blob = await new Promise((resolve) => canvas.toBlob(resolve, 'image/jpeg', 0.85));
    if (!blob) throw new Error('No se pudo preparar la foto.');
    return blob;
  }

  window.TripTaleDiario = {
    shrink,
    list: async (trip) => asPromise((await store('readonly')).getAll(range(trip))),
    async save(trip, event, blob, caption) {
      navigator.storage?.persist?.(); // pide al navegador que no la borre por falta de espacio
      return asPromise((await store('readwrite')).put({ trip, event, blob, caption }));
    },
    remove: async (trip, event) => asPromise((await store('readwrite')).delete([trip, event])),
    clear: async (trip) => asPromise((await store('readwrite')).delete(range(trip))),
  };
})();
