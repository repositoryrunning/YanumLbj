// URL Web App Google Apps Script (/exec)
var GAS_API_URL = 'https://script.google.com/macros/s/AKfycbwd1gf9L-eizGog3zvoHgxFGSJnIf6F7p9dfBb_fITdN5VleLNzetIq94-MeM5eRy2S4w/exec';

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
  function createRunner(successHandler, failureHandler, userObject) {
    return new Proxy({}, {
      get: function (_, prop) {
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
          var args = Array.prototype.slice.call(arguments);

          fetch(GAS_API_URL, {
            method: 'POST',
            redirect: 'follow',
            headers: {
              'Content-Type': 'text/plain;charset=utf-8'
            },
            body: JSON.stringify({
              action: String(prop),
              args: args
            })
          })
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
            if (typeof successHandler === 'function') {
              successHandler(data, userObject);
            }
          })
          .catch(function (err) {
            if (typeof failureHandler === 'function') {
              failureHandler(err, userObject);
            } else {
              console.error('GAS API Error [' + String(prop) + ']:', err);
            }
          });
        };
      }
    });
  }

  if (!window.google || !window.google.script || !window.google.script.run) {
    window.google = window.google || {};
    window.google.script = {
      get run() {
        return createRunner(null, null, null);
      }
    };
  }
})();