/**
 * Clipboard Copy (Outlook/Gmail Rich HTML) and Download Utilities
 * (Standalone HTML, Excel .xls Workbook, Raw JSON, and Print/PDF).
 */

window.ExportUtils = (function () {
  function sanitizeFileName(name) {
    return String(name || 'Status_Report')
      .replace(/[<>:"/\\|?*]+/g, '_')
      .replace(/\s+/g, '_')
      .replace(/_+/g, '_')
      .slice(0, 120);
  }

  function triggerDownload(content, filename, mimeType) {
    const blob = new Blob([content], { type: mimeType });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1500);
  }

  /**
   * Copies Outlook-ready Rich HTML + Plain Text to the system clipboard.
   * Uses modern ClipboardItem API with automatic DOM selection fallback so it works
   * reliably on http://localhost, https://, and file://.
   */
  async function copyRichReport(htmlContent, plainText, previewContainerEl) {
    // Method 1: Modern Rich Clipboard API (text/html + text/plain)
    if (navigator.clipboard && typeof window.ClipboardItem !== 'undefined') {
      try {
        const htmlBlob = new Blob([htmlContent], { type: 'text/html' });
        const textBlob = new Blob([plainText], { type: 'text/plain' });
        await navigator.clipboard.write([
          new ClipboardItem({
            'text/html': htmlBlob,
            'text/plain': textBlob
          })
        ]);
        return { ok: true, method: 'clipboard-api' };
      } catch {
        // Fall through to execCommand fallback
      }
    }

    // Method 2: DOM Range Selection + execCommand('copy') fallback
    const target = previewContainerEl || (() => {
      const temp = document.createElement('div');
      temp.style.position = 'fixed';
      temp.style.left = '-9999px';
      temp.style.top = '0';
      temp.style.background = '#FFFFFF';
      temp.innerHTML = htmlContent;
      document.body.appendChild(temp);
      return temp;
    })();

    const isTemp = !previewContainerEl;
    try {
      const range = document.createRange();
      range.selectNodeContents(target);
      const selection = window.getSelection();
      selection.removeAllRanges();
      selection.addRange(range);
      const copied = document.execCommand('copy');
      selection.removeAllRanges();
      if (!copied) throw new Error('execCommand copy returned false');
      return { ok: true, method: 'execCommand' };
    } finally {
      if (isTemp && target.parentNode) {
        target.parentNode.removeChild(target);
      }
    }
  }

  async function copyPlainText(text) {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      try {
        await navigator.clipboard.writeText(text);
        return true;
      } catch {
        // fallback below
      }
    }
    const ta = document.createElement('textarea');
    ta.value = text;
    ta.style.position = 'fixed';
    ta.style.left = '-9999px';
    document.body.appendChild(ta);
    ta.select();
    const ok = document.execCommand('copy');
    document.body.removeChild(ta);
    return ok;
  }

  /**
   * Downloads a standalone Outlook-ready .html file.
   */
  function downloadHtml(subject, bodyHtml) {
    const doc = `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <title>${subject.replace(/</g, '&lt;')}</title>
</head>
<body style="margin:20px;background:#FFFFFF;font-family:Calibri,Arial,sans-serif;">
  <div style="margin-bottom:14px;padding:8px 12px;background:#F3F4F6;border:1px solid #D1D5DB;font-size:12px;">
    <strong>Email Subject:</strong> ${subject.replace(/</g, '&lt;')}
  </div>
  ${bodyHtml}
</body>
</html>`;
    const fileName = `${sanitizeFileName(subject)}.html`;
    triggerDownload(doc, fileName, 'text/html;charset=utf-8');
    return fileName;
  }

  /**
   * Downloads an Excel-compatible .xls workbook preserving all tables, headers, and RAG fills.
   */
  function downloadExcel(subject, bodyHtml) {
    const xlsDoc = `<html xmlns:o="urn:schemas-microsoft-com:office:office"
      xmlns:x="urn:schemas-microsoft-com:office:excel"
      xmlns="http://www.w3.org/TR/REC-html40">
<head>
  <meta charset="UTF-8" />
  <!--[if gte mso 9]><xml>
    <x:ExcelWorkbook><x:ExcelWorksheets><x:ExcelWorksheet>
      <x:Name>Status Report</x:Name>
      <x:WorksheetOptions><x:DisplayGridlines/></x:WorksheetOptions>
    </x:ExcelWorksheet></x:ExcelWorksheets></x:ExcelWorkbook>
  </xml><![endif]-->
  <style>
    table { border-collapse: collapse; mso-table-lspace: 0pt; mso-table-rspace: 0pt; }
    td, th { mso-number-format: "\\@"; }
  </style>
</head>
<body>
  ${bodyHtml}
</body>
</html>`;
    const fileName = `${sanitizeFileName(subject)}.xls`;
    triggerDownload(xlsDoc, fileName, 'application/vnd.ms-excel;charset=utf-8');
    return fileName;
  }

  /**
   * Downloads the structured report JSON snapshot for archival or audit.
   */
  function downloadJson(subject, model) {
    const fileName = `${sanitizeFileName(subject)}.json`;
    triggerDownload(JSON.stringify(model, null, 2), fileName, 'application/json;charset=utf-8');
    return fileName;
  }

  return {
    copyRichReport,
    copyPlainText,
    downloadHtml,
    downloadExcel,
    downloadJson
  };
})();
