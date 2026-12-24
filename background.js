// Open the panel from the action click ourselves: with
// openPanelOnActionClick, Chrome does not grant activeTab, and
// captureVisibleTab then fails. Handling the click grants activeTab
// for that tab (until it navigates), which snapshot capture needs.
chrome.sidePanel.setPanelBehavior({ openPanelOnActionClick: false });
chrome.action.onClicked.addListener(tab => {
  chrome.sidePanel.open({ windowId: tab.windowId });
});
