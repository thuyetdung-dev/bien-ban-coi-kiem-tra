/* Áp giao diện sáng / tối đã chọn trước khi trang hiện ra, để không bị nháy màu. */
(function () {
  try {
    var t = localStorage.getItem('bbct_theme');
    if (t === '"light"' || t === '"dark"') document.documentElement.dataset.theme = JSON.parse(t);
  } catch (e) {}
})();
