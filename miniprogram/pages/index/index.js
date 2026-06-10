// pages/index/index.js
const app = getApp();

Page({
  data: {
    fileName: '',       // 选中的文件名
    filePath: '',       // 本地临时路径
    fileSize: '',       // 文件大小描述
    status: 'idle',     // idle | uploading | success | error
    errMsg: '',
    progress: 0,
    tips: [
      '支持 .docx 格式，文件大小不超过 20MB',
      '排版规范：标题二号方正小标宋、正文三号仿宋、固定行距28磅',
      '一级标题"一、"使用黑体，二级"（一）"楷体',
      '页边距：上37mm 下35mm 左28mm 右26mm',
    ]
  },

  // 选择文件
  chooseFile() {
    wx.chooseMessageFile({
      count: 1,
      type: 'file',
      extension: ['docx'],
      success: (res) => {
        const file = res.tempFiles[0];
        const sizeKB = (file.size / 1024).toFixed(1);
        const sizeMB = (file.size / 1024 / 1024).toFixed(2);
        this.setData({
          fileName: file.name,
          filePath: file.path,
          fileSize: file.size > 1024 * 1024 ? `${sizeMB} MB` : `${sizeKB} KB`,
          status: 'idle',
          errMsg: '',
          progress: 0
        });
      },
      fail: (err) => {
        if (err.errMsg && !err.errMsg.includes('cancel')) {
          wx.showToast({ title: '选择文件失败', icon: 'error' });
        }
      }
    });
  },

  // 上传并排版
  startFormat() {
    if (!this.data.filePath) {
      wx.showToast({ title: '请先选择文档', icon: 'none' });
      return;
    }

    this.setData({ status: 'uploading', progress: 10, errMsg: '' });

    const apiBase = app.globalData.apiBase;

    const uploadTask = wx.uploadFile({
      url: `${apiBase}/api/format`,
      filePath: this.data.filePath,
      name: 'document',
      header: { 'content-type': 'multipart/form-data' },
      success: (res) => {
        try {
          const data = JSON.parse(res.data);
          if (data.success) {
            this.setData({ status: 'success', progress: 100 });
            app.globalData.taskId   = data.task_id;
            app.globalData.filename = data.filename;
            // 跳转结果页
            setTimeout(() => {
              wx.navigateTo({ url: `/pages/result/result?taskId=${data.task_id}&filename=${encodeURIComponent(data.filename)}` });
              this.resetState();
            }, 600);
          } else {
            this.setData({ status: 'error', errMsg: data.error || '排版失败，请重试', progress: 0 });
          }
        } catch (e) {
          this.setData({ status: 'error', errMsg: '服务器返回异常', progress: 0 });
        }
      },
      fail: (err) => {
        this.setData({
          status: 'error',
          errMsg: err.errMsg || '网络错误，请检查服务是否启动',
          progress: 0
        });
      }
    });

    // 监听进度
    uploadTask.onProgressUpdate((res) => {
      const p = Math.min(90, Math.floor(res.progress * 0.9));
      this.setData({ progress: Math.max(this.data.progress, p) });
    });
  },

  resetState() {
    this.setData({ fileName: '', filePath: '', fileSize: '', status: 'idle', progress: 0, errMsg: '' });
  }
});
