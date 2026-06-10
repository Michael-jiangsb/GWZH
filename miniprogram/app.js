// app.js
App({
  globalData: {
    // 开发环境：本机IP，生产环境替换为服务器域名
    // 微信小程序要求 HTTPS，本地调试可在开发工具中勾选「不校验合法域名」
    apiBase: 'http://localhost:5000',
    taskId: '',
    filename: ''
  },

  onLaunch() {
    console.log('公文排版小程序启动');
  }
});
