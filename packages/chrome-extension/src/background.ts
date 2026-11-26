// Service worker: the toolbar button opens the launcher page in a new tab.
chrome.action.onClicked.addListener(() => {
  void chrome.tabs.create({ url: chrome.runtime.getURL('launcher.html') });
});
