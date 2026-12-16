/* 新竹縣建築師公會行事曆｜背景接收每日早報通知（Firebase 雲端訊息）
 * 由 build.py 依 firebase設定.json 產生 firebase-messaging-sw.js，放在網站根目錄（與 index.html 同層）
 * 這裡的設定值是公開的網頁設定，不是密碼 */
// 網頁開著時由網頁自己顯示的通知：點了打開行事曆
self.addEventListener('notificationclick', e => {
  const url = e.notification.data && e.notification.data.url;
  if (!url) return;            // 其他通知交給 Firebase 處理
  e.notification.close();
  e.waitUntil(clients.matchAll({ type: 'window', includeUncontrolled: true }).then(list => {
    for (const c of list) if (c.url.indexOf(url) === 0 && 'focus' in c) return c.focus();
    return clients.openWindow(url);
  }));
});
importScripts('https://www.gstatic.com/firebasejs/10.14.1/firebase-app-compat.js');
importScripts('https://www.gstatic.com/firebasejs/10.14.1/firebase-messaging-compat.js');
firebase.initializeApp({"apiKey": "AIzaSyBepJkLn_yH7m1ihRiucG4xv2obdVS2XbM", "authDomain": "hcaa-calendar.firebaseapp.com", "projectId": "hcaa-calendar", "storageBucket": "hcaa-calendar.firebasestorage.app", "messagingSenderId": "559696829761", "appId": "1:559696829761:web:3a80ee866e1280472915c0"});
firebase.messaging();          // 收到含 notification 的訊息時自動跳出，點了開 fcm_options.link
