// Handle the action click ourselves: openPanelOnActionClick does not
// grant activeTab, and snapshot capture (captureVisibleTab) needs it.
chrome.sidePanel.setPanelBehavior({ openPanelOnActionClick: false });
chrome.action.onClicked.addListener(tab => {
  chrome.sidePanel.open({ windowId: tab.windowId });
});
