/*
 * Netlify-only replacement for google.script.run.
 * Sends each call to the deployed Apps Script web app (doPost in Code.js)
 * and calls the success/failure handlers like google.script.run does.
 * Injected into the pages at build time; not used inside Apps Script.
 */
(function () {
  var API_URL = 'https://script.google.com/macros/s/AKfycbwF8V8scD2qvTKjRBlfeiJDBTOc3NuzMt7jX9E0Ss9OiMD4Ej_5Ta3KbxX_40z91Z2N/exec';

  // Maps each server function to the doPost body it expects.
  var ACTIONS = {
    getPublicData: function () { return {}; },
    createBooking: function (payload) { return { payload: payload }; },
    adminLogin: function (password) { return { password: password }; },
    adminGetData: function (token) { return { token: token }; },
    adminSaveRow: function (token, sheetName, rowObject) { return { token: token, sheetName: sheetName, rowObject: rowObject }; },
    adminDeleteRow: function (token, sheetName, key) { return { token: token, sheetName: sheetName, key: key }; },
    adminUploadImage: function (token, fileName, mimeType, base64) { return { token: token, fileName: fileName, mimeType: mimeType, base64: base64 }; }
  };

  function runner(onSuccess, onFailure) {
    var r = {
      withSuccessHandler: function (fn) { return runner(fn, onFailure); },
      withFailureHandler: function (fn) { return runner(onSuccess, fn); }
    };
    Object.keys(ACTIONS).forEach(function (name) {
      r[name] = function () {
        var body = ACTIONS[name].apply(null, arguments);
        body.action = name;
        // text/plain avoids a CORS preflight, which Apps Script cannot answer.
        fetch(API_URL, {
          method: 'POST',
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: JSON.stringify(body)
        })
          .then(function (res) { return res.json(); })
          .then(function (data) {
            if (data && data.ok === false) throw new Error(data.error || 'Terjadi kesalahan.');
            if (onSuccess) onSuccess(data);
          })
          .catch(function (err) {
            if (onFailure) onFailure(err instanceof Error ? err : new Error(String(err)));
            else console.error(err);
          });
      };
    });
    return r;
  }

  window.google = window.google || {};
  window.google.script = window.google.script || {};
  window.google.script.run = runner(null, null);
})();
