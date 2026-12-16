/* WPS 功能区运行时与任务窗格运行时彼此独立。入口只负责打开共用界面。 */
(function () {
  'use strict';
  var pane;
  var paneId;
  var paneUrl;
  var paneOwner;
  var paneLookup;
  var creationFailed = false;
  var retryMessage = '创建小帮手窗格时出错。请检查是否已有窗格，没有时可点“重新加载窗格”重试。';
  var busy = false;
  var base = window.location.origin + '/';

  function helperUrl(app) {
    var path = window.location.pathname || '';
    if (/^\/wps\/sheet(?:\/|$)/.test(path)) return base + '?host=wps&kind=sheet';
    if (/^\/wps\/writer(?:\/|$)/.test(path)) return base + '?host=wps&kind=text';
    try {
      if (app.ActiveWorkbook) return base + '?host=wps&kind=sheet';
    } catch (_) {
      /* 文字宿主无 ActiveWorkbook。 */
    }
    return base + '?host=wps&kind=text';
  }

  function showHelper(reload) {
    if (busy) return false;
    busy = true;
    try {
      var api = window.wps;
      var app = window.Application || (api && api.Application) || api;
      if (creationFailed) {
        // A host exception may occur after creating a pane. Never retry on an ordinary open.
        if (!reload || typeof window.confirm !== 'function') {
          window.alert(retryMessage);
          return false;
        }
        if (
          !window.confirm(
            '上次创建时出错，WPS 可能已打开窗格。确认没有小帮手窗格，再尝试创建一个吗？',
          )
        )
          return false;
      }
      var first = !paneUrl || creationFailed;
      if (first) {
        var owner = app && typeof app.CreateTaskPane === 'function' ? app : api;
        if (!app || !owner || typeof owner.CreateTaskPane !== 'function') {
          window.alert('请从支持加载项的 WPS 内打开小帮手。');
          return false;
        }
        paneUrl = helperUrl(app);
        var created;
        try {
          created = owner.CreateTaskPane(paneUrl);
        } catch (_) {
          creationFailed = true;
          window.alert(retryMessage);
          return false;
        }
        creationFailed = false;
        if (Number.isSafeInteger(created) || (typeof created === 'string' && created.trim())) {
          paneId = created;
          paneOwner = owner;
        } else if (created && typeof created === 'object') pane = created;
      }
      if (paneId !== undefined) {
        // A handle can outlive its JS wrapper. Resolve it on the same bridge on every user action.
        if (!paneLookup) {
          var lookup =
            typeof paneOwner.GetTaskPane === 'function' ? paneOwner : paneOwner === app ? api : app;
          if (lookup && typeof lookup.GetTaskPane === 'function') paneLookup = lookup;
        }
        pane = paneLookup && paneLookup.GetTaskPane(paneId);
      }
      if (!pane || typeof pane !== 'object') {
        pane = undefined;
        window.alert('WPS 未返回可用的窗格。请检查已打开的窗格，必要时保存工作并重启 WPS。');
        return false;
      }
      if (reload && !first) {
        if (typeof pane.Navigate !== 'function' || typeof window.confirm !== 'function') {
          window.alert('此版本无法重新加载窗格。请先保存工作，再重启 WPS。');
          return false;
        }
        if (
          !window.confirm(
            '重新加载会回到小帮手首页。窗格中的草稿、导入数据和恢复记录可能丢失。确定继续吗？',
          )
        )
          return false;
        if (pane.Navigate(paneUrl) === false) {
          window.alert('WPS 未能重新加载窗格。请检查小帮手是否正在运行。');
          return false;
        }
      }
      if (first) {
        try {
          pane.Width = 400;
        } catch (_) {
          /* 不能调整宽度时使用宿主默认宽度。 */
        }
      }
      pane.Visible = true;
      return true;
    } catch (_) {
      if (paneId !== undefined) pane = undefined;
      window.alert('无法显示小帮手。请检查服务是否正在运行，必要时保存工作并重启 WPS。');
      return false;
    } finally {
      busy = false;
    }
  }

  window.OnAddinLoad = function () {
    return true;
  };
  window.OnOpenHelper = function () {
    return showHelper(false);
  };
  window.OnReloadHelper = function () {
    return showHelper(true);
  };
})();
