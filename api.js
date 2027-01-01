// URL Web App Google Apps Script (/exec)
var GAS_API_URL = 'https://script.google.com/macros/s/AKfycbwd1gf9L-eizGog3zvoHgxFGSJnIf6F7p9dfBb_fITdN5VleLNzetIq94-MeM5eRy2S4w/exec';

// Batas waktu tunggu respons server (ms)
var GAS_TIMEOUT_DEFAULT_MS = 30000; // 30 detik untuk operasi standar
var GAS_TIMEOUT_HEAVY_MS   = 60000; // 60 detik untuk laporan, backup, dan export besar

var GAS_HEAVY_ACTIONS = {
  getDashboardBundle: true,
  getLaporanBulananDashboard: true,
  getLaporanKtpPdfData: true,
  exportDataKeExcel: true,
  generateExcelFromKKRows: true,
  generateExcelFromKematianRows: true,
  generateExcelFromPindahRows: true,
  previewBackupDeleteData: true,
  backupDataByFilterToExcel: true,
  deleteDataByFilter: true
};

// Deteksi ?mode=operator dari URL browser (pengganti template GAS)
var APP_MODE = (function () {
  try {
    var params = new URLSearchParams(window.location.search);
    return (params.get('mode') || 'public').toLowerCase().trim();
  } catch (e) {
    return 'public';
  }
})();

(function () {
  function getTimeoutMs(actionName) {
    return GAS_HEAVY_ACTIONS[actionName] ? GAS_TIMEOUT_HEAVY_MS : GAS_TIMEOUT_DEFAULT_MS;
  }

  function createRunner(successHandler, failureHandler, userObject) {
    return new Proxy({}, {
      get: function (_, prop) {
        // Cegah Proxy memicu panggilan GAS saat diperiksa oleh Promise/JSON/Symbol
        if (typeof prop === 'symbol' || prop === 'then' || prop === 'toJSON') {
          return undefined;
        }
        if (prop === 'withSuccessHandler') {
          return function (fn) { return createRunner(fn, failureHandler, userObject); };
        }
        if (prop === 'withFailureHandler') {
          return function (fn) { return createRunner(successHandler, fn, userObject); };
        }
        if (prop === 'withUserObject') {
          return function (obj) { return createRunner(successHandler, failureHandler, obj); };
        }

        return function () {
          var actionName = String(prop);
          var args = Array.prototype.slice.call(arguments);
          var timeoutMs = getTimeoutMs(actionName);

          if (typeof navigator !== 'undefined' && navigator.onLine === false) {
            var offlineErr = new Error('Tidak ada koneksi internet. Periksa jaringan Anda lalu coba lagi.');
            Promise.resolve().then(function () {
              if (typeof failureHandler === 'function') {
                failureHandler(offlineErr, userObject);
              } else {
                console.error('GAS API Offline [' + actionName + ']:', offlineErr);
              }
            });
            return;
          }

          var controller = (typeof AbortController !== 'undefined') ? new AbortController() : null;
          var timeoutId = null;

          if (controller) {
            timeoutId = setTimeout(function () {
              controller.abort();
            }, timeoutMs);
          }

          var fetchOptions = {
            method: 'POST',
            redirect: 'follow',
            cache: 'no-store',
            headers: {
              'Content-Type': 'text/plain;charset=utf-8'
            },
            body: JSON.stringify({
              action: actionName,
              args: args
            })
          };

          if (controller) {
            fetchOptions.signal = controller.signal;
          }

          fetch(GAS_API_URL, fetchOptions)
            .then(function (response) {
              if (!response.ok) {
                throw new Error('Gagal terhubung ke server (HTTP ' + response.status + ')');
              }
              return response.text();
            })
            .then(function (rawText) {
              var data;
              try {
                data = JSON.parse(rawText);
              } catch (parseErr) {
                throw new Error('Respons server bukan JSON. Pastikan akses deploy GAS diset ke "Siapa saja (Anyone)".');
              }
              if (data && data.__apiError) {
                throw new Error(data.message || 'Terjadi kesalahan pada server GAS.');
              }
              return { __ok: true, data: data };
            })
            .catch(function (err) {
              var finalErr = err;
              if (err && err.name === 'AbortError') {
                finalErr = new Error('Waktu tunggu koneksi habis (' + Math.round(timeoutMs / 1000) + ' detik). Jaringan sedang lambat, silakan coba lagi.');
              } else if (err && (err.message === 'Failed to fetch' || err.message === 'Load failed' || err.name === 'TypeError')) {
                finalErr = new Error('Gagal terhubung ke server. Periksa koneksi internet atau akses ke script.google.com.');
              }
              return { __ok: false, err: finalErr };
            })
            .finally(function () {
              if (timeoutId) {
                clearTimeout(timeoutId);
                timeoutId = null;
              }
            })
            .then(function (result) {
              if (!result) return;
              if (result.__ok) {
                if (typeof successHandler === 'function') {
                  try {
                    successHandler(result.data, userObject);
                  } catch (cbErr) {
                    console.error('GAS API SuccessHandler Error [' + actionName + ']:', cbErr);
                  }
                }
              } else {
                if (typeof failureHandler === 'function') {
                  try {
                    failureHandler(result.err, userObject);
                  } catch (cbErr) {
                    console.error('GAS API FailureHandler Error [' + actionName + ']:', cbErr);
                  }
                } else {
                  console.error('GAS API Error [' + actionName + ']:', result.err);
                }
              }
            });
        };
      }
    });
  }

  window.google = window.google || {};
  window.google.script = window.google.script || {};

  if (!window.google.script.run) {
    Object.defineProperty(window.google.script, 'run', {
      configurable: true,
      get: function () {
        return createRunner(null, null, null);
      }
    });
  }
})();
