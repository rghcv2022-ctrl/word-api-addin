Office.onReady(() => {});
function action() {}
if (typeof Office !== 'undefined' && Office.actions) {
  Office.actions.associate('action', action);
}
