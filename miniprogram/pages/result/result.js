// pages/result/result.js
const app = getApp();

Page({
  data: {
    taskId: '',
    filename: '',
    downloading: false,
    downloaded: false,
    savedPath: ''
  },

  onLoad(options) {
    this.setData({
      taskId:   options.taskId   || app.globalData.taskId,
      filename: decodeURIComponent(options.filename || app.globalData.filename || '排版结果.docx')
    });
  },

  // 下载排版结果
  downloadFile() {
    if (this.data.downloading) return;
    const { taskId, filename } = this.data;
    const apiBase = app.globalData.apiBase;

    this.setData({ downloading: true });

    wx.downloadFile({
      url: `${apiBase}/api/download/${taskId}`,
      success: (res) => {
        if (res.statusCode === 200) {
          // 保存到本地相册/文件
          wx.saveFileToDisk ? this._saveWithDisk(res.tempFilePath, filename) : this._saveWithSystem(res.tempFilePath, filename);
        } else {
          wx.showToast({ title: '文件已过期，请重新排版', icon: 'none' });
          this.setData({ downloading: false });
        }
      },
      fail: (err) => {
        wx.showToast({ title: err.errMsg || '下载失败', icon: 'error' });
        this.setData({ downloading: false });
      }
    });
  },

  _saveWithSystem(tempPath, filename) {
    wx.saveFile({
      tempFilePath: tempPath,
      success: (res) => {
        this.setData({ downloading: false, downloaded: true, savedPath: res.savedFilePath });
        wx.showModal({
          title: '下载成功',
          content: `文件已保存到手机，文件名：${filename}`,
          showCancel: false
        });
      },
      fail: () => {
        // 若保存失败，尝试打开预览
        wx.openDocument({
          filePath: tempPath,
          fileType: 'docx',
          showMenu: true,
          fail: () => wx.showToast({ title: '请长按后转发保存', icon: 'none' })
        });
        this.setData({ downloading: false });
      }
    });
  },

  _saveWithDisk(tempPath, filename) {
    const fs = wx.getFileSystemManager();
    const savePath = `${wx.env.USER_DATA_PATH}/${filename}`;
    fs.saveFile({
      tempFilePath: tempPath,
      filePath: savePath,
      success: () => {
        this.setData({ downloading: false, downloaded: true, savedPath: savePath });
        wx.showModal({
          title: '下载成功',
          content: `文件已保存，可在「聊天文件」中查看`,
          showCancel: false
        });
      },
      fail: () => {
        this.setData({ downloading: false });
        wx.showToast({ title: '保存失败，请重试', icon: 'error' });
      }
    });
  },

  // 返回首页重新排版
  goBack() {
    wx.navigateBack();
  },

  // 预览（打开文档）
  previewFile() {
    if (!this.data.savedPath) {
      wx.showToast({ title: '请先下载文件', icon: 'none' });
      return;
    }
    wx.openDocument({
      filePath: this.data.savedPath,
      fileType: 'docx',
      showMenu: true,
      fail: () => wx.showToast({ title: '无法预览，请用第三方应用打开', icon: 'none' })
    });
  }
});
