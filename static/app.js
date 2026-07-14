// BI看板Pro - 前端逻辑
var selectedFile = null;
var currentResult = null;

function $(id) { return document.getElementById(id); }

// === 文件上传 ===
function onFileSelected(input) {
  if (input.files.length > 0) {
    var f = input.files[0];
    var ext = f.name.substring(f.name.lastIndexOf('.')).toLowerCase();
    if (ext !== '.xlsx' && ext !== '.xls') {
      alert('请选择Excel文件(.xlsx或.xls)');
      return;
    }
    selectedFile = f;
    $('fileName').textContent = f.name;
    $('fileSize').textContent = formatSize(f.size);
    $('fileType').textContent = ext.replace('.', '').toUpperCase();
    $('uploadEmpty').style.display = 'none';
    $('uploadDone').style.display = 'flex';
    $('uploadArea').classList.add('has-file');
  }
}

function clearFile(e) {
  if (e) e.stopPropagation();
  selectedFile = null;
  $('fileInput').value = '';
  $('uploadEmpty').style.display = 'block';
  $('uploadDone').style.display = 'none';
  $('uploadArea').classList.remove('has-file');
}

function formatSize(bytes) {
  if (bytes < 1024) return bytes + ' B';
  if (bytes < 1048576) return (bytes / 1024).toFixed(1) + ' KB';
  return (bytes / 1048576).toFixed(2) + ' MB';
}

// 拖拽支持
document.addEventListener('DOMContentLoaded', function() {
  var area = $('uploadArea');
  if (area) {
    area.addEventListener('dragover', function(e) { e.preventDefault(); area.classList.add('dragover'); });
    area.addEventListener('dragleave', function(e) { e.preventDefault(); area.classList.remove('dragover'); });
    area.addEventListener('drop', function(e) {
      e.preventDefault();
      area.classList.remove('dragover');
      if (e.dataTransfer.files.length > 0) {
        var f = e.dataTransfer.files[0];
        var ext = f.name.substring(f.name.lastIndexOf('.')).toLowerCase();
        if (ext === '.xlsx' || ext === '.xls') {
          selectedFile = f;
          $('fileName').textContent = f.name;
          $('fileSize').textContent = formatSize(f.size);
          $('fileType').textContent = ext.replace('.', '').toUpperCase();
          $('uploadEmpty').style.display = 'none';
          $('uploadDone').style.display = 'flex';
          $('uploadArea').classList.add('has-file');
        } else {
          alert('请选择Excel文件');
        }
      }
    });
  }
  loadHistory();
});

// 关闭页面后后端自动退出（心跳方案：前端定期发心跳，后端超时退出）
// 不用 beforeunload，因为它在刷新、表单提交等场景也会误触发
var heartbeatTimer = setInterval(function() {
  fetch('/api/heartbeat', { method: 'POST', cache: 'no-store' }).catch(function(){});
}, 5000);

// 页面隐藏（切到其他标签/最小化）不退出，只有真正关闭才停心跳
// 心跳停止后后端会检测超时自行退出

// === 生成看板 ===
function generate() {
  if (!selectedFile) {
    alert('请先选择Excel文件');
    return;
  }

  var formData = new FormData();
  formData.append('file', selectedFile);
  var title = $('dashTitle').value.trim();
  var owner = $('dashOwner').value.trim();
  var dateRange = $('dashDate').value.trim();
  if (title) formData.append('title', title);
  if (owner) formData.append('owner', owner);
  if (dateRange) formData.append('date_range', dateRange);

  // 显示进度
  showProgress('正在生成看板...');
  clearLog();
  appendLog('开始生成BI看板...');
  $('generateBtn').disabled = true;

  fetch('/api/generate', { method: 'POST', body: formData })
    .then(function(r) { return r.json(); })
    .then(function(data) {
      hideProgress();
      $('generateBtn').disabled = false;

      if (data.logs) {
        data.logs.forEach(function(l) { appendLog(l); });
      }

      if (data.ok) {
        currentResult = data;
        showResult(data);
        appendLog('生成成功: ' + data.output_name);
      } else {
        appendLog('错误: ' + (data.error || '未知错误'), 'err');
        alert(data.error || '生成失败');
      }
    })
    .catch(function(err) {
      hideProgress();
      $('generateBtn').disabled = false;
      appendLog('请求失败: ' + err.message, 'err');
      alert('请求失败: ' + err.message);
    });
}

// === 结果展示 ===
function showResult(data) {
  var html = '<div class="result-meta" style="padding:16px">';
  html += '<p style="font-size:16px;color:var(--text);margin-bottom:8px">看板已生成</p>';
  html += '<p style="font-size:12px;color:var(--text-dim)">文件: ' + escapeHtml(data.output_name) + '</p>';
  html += '<p style="font-size:12px;color:var(--text-dim)">大小: ' + data.size_kb + ' KB</p>';
  html += '</div>';
  $('resultArea').innerHTML = html;
  $('resultActions').style.display = 'flex';
}

function openResult() {
  if (currentResult) {
    window.open(currentResult.output_url, '_blank');
  }
}

function downloadResult() {
  if (currentResult) {
    var a = document.createElement('a');
    a.href = currentResult.output_url;
    a.download = currentResult.output_name || 'dashboard.html';
    a.click();
  }
}

// === 视图切换 ===
function switchView(view) {
  $('navGenerate').classList.toggle('active', view === 'generate');
  $('navHistory').classList.toggle('active', view === 'history');
  $('viewGenerate').style.display = view === 'generate' ? 'block' : 'none';
  $('viewHistory').style.display = view === 'history' ? 'block' : 'none';
  if (view === 'history') loadHistory();
}

// === 进度遮罩 ===
function showProgress(text) {
  $('progressOverlay').style.display = 'flex';
  $('progressTitle').textContent = text || '处理中...';
}
function hideProgress() {
  $('progressOverlay').style.display = 'none';
}

// === 日志 ===
function clearLog() {
  $('logContent').innerHTML = '';
}
function appendLog(msg, type) {
  var time = new Date().toLocaleTimeString('zh-CN', { hour12: false });
  var line = document.createElement('div');
  line.className = 'log-line' + (type === 'err' ? ' log-err' : type === 'ok' ? ' log-ok' : '');
  line.textContent = '[' + time + '] ' + msg;
  $('logContent').appendChild(line);
  $('logContent').scrollTop = $('logContent').scrollHeight;
}

// === 历史记录 ===
function loadHistory() {
  fetch('/api/history')
    .then(function(r) { return r.json(); })
    .then(function(data) {
      var list = $('historyList');
      if (!data || data.length === 0) {
        list.innerHTML = '<div class="empty">暂无记录</div>';
        return;
      }
      var html = '';
      data.forEach(function(item) {
        html += '<div class="history-item">';
        html += '<div class="history-meta">';
        html += '<div class="h-title">' + escapeHtml(item.title || '未命名') + '</div>';
        html += '<div class="h-detail">' + escapeHtml(item.time || '') + ' | ' + escapeHtml(item.filename || '') + ' | ' + (item.size_kb || 0) + 'KB</div>';
        html += '</div>';
        html += '<div class="history-actions">';
        html += '<button class="action-pill primary" onclick="openHistory(\'' + item.output_name + '\')">打开</button>';
        html += '<button class="action-pill" onclick="deleteOutput(\'' + item.output_name + '\')">删除</button>';
        html += '</div>';
        html += '</div>';
      });
      list.innerHTML = html;
    })
    .catch(function() {
      $('historyList').innerHTML = '<div class="empty">加载失败</div>';
    });
}

function clearHistory() {
  if (!confirm('确定清空历史记录？')) return;
  fetch('/api/history/clear', { method: 'POST' })
    .then(function() { loadHistory(); });
}

function openHistory(name) {
  window.open('/output/' + name, '_blank');
}

function deleteOutput(name) {
  if (!confirm('确定删除此文件？')) return;
  fetch('/api/delete-output', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ filename: name })
  }).then(function() { loadHistory(); });
}

// === 工具函数 ===
function escapeHtml(s) {
  return String(s || '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}
function escapeJs(s) {
  return String(s || '').replace(/\\/g,'\\\\').replace(/'/g,"\\'").replace(/\n/g,'\\n');
}
