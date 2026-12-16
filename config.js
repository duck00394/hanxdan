// 每一團喊單一組設定。網址加 ?c=代號 可以切換，例如 /?c=clinic
// 沒有加 ?c= 的時候，用第一組。
window.SITE = {
  // 你的脆帳號（不用打 @），客人喊單後會看到「私訊 @你的帳號」按鈕。留空就不顯示按鈕。
  threads: "mochigokoro11",
  fee: 30,
  campaigns: {
    clinic: {
      name: "吉伊卡哇診所",
      // 貼上 Apps Script 部署後的「網頁應用程式網址」（https://script.google.com/macros/s/.../exec）
      api: "https://script.google.com/macros/s/AKfycbzTsuZBYnf2j23VWO9prDx-ycaeKLRob9PoOUKpqzifi4s0hrTdpzhIPjhgO2wa3dTqPQ/exec"
    }
  }
};
