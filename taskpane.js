'use strict';
(function () {
  const el = id => document.getElementById(id);
  const set = (id, value) => { el(id).textContent = value; };
  let ready = false;

  function inspect() {
    set('js-status', 'Loaded successfully');
    if (!window.Office || typeof Office.onReady !== 'function') {
      set('office-status', 'Unavailable');
      set('host-status', 'Not detected');
      set('item-status', 'Not detected');
      set('message', 'Office.js is not available. Check hosting, network, and Outlook context.');
      return;
    }
    if (!ready) {
      set('office-status', 'Loading / waiting for Office host');
      set('message', 'If this remains unchanged, check the browser console and Office.js network request.');
      return;
    }
    const context = Office.context;
    set('office-status', 'Ready');
    set('host-status', String(context.host || 'Unknown'));
    const item = context.mailbox && context.mailbox.item;
    set('item-status', item ? String(item.itemType || 'Item detected') : 'No Outlook item detected');
    set('message', item ? 'Office.js can access an Outlook item. No changes were made.' : 'Open this add-in from a supported Outlook item compose window.');
  }

  document.addEventListener('DOMContentLoaded', function () {
    el('check-button').addEventListener('click', inspect);
    inspect();
    if (window.Office && typeof Office.onReady === 'function') {
      Office.onReady(function () { ready = true; inspect(); }).catch(function (error) {
        set('office-status', 'Initialization failed');
        set('message', String(error && error.message || error));
      });
    }
  });
})();
