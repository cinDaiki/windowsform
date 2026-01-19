(function(){
    window.Exports = window.Exports || {};

    function escapeDelimited(value, delimiter, alwaysQuote) {
        var s = value == null ? '' : String(value);
        var del = delimiter;
        var delClass = del === '\t' ? '\\t' : del.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
        var re = new RegExp('[\\r\\n"' + delClass + ']');
        var needsQuotes = alwaysQuote || re.test(s);
        if (needsQuotes) {
            return '"' + s.replace(/"/g, '""') + '"';
        }
        return s;
    }

    function excelSafeText(value) {
        var s = value == null ? '' : String(value);
        if (!s) return '';
        if (/^[=+\-@]/.test(s)) return "'" + s;
        return s;
    }

    function xmlEscape(value) {
        return String(value)
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/\"/g, '&quot;')
            .replace(/'/g, '&apos;');
    }

    function htmlEscape(value) {
        return String(value)
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/\"/g, '&quot;')
            .replace(/'/g, '&#39;');
    }

    function stringifyChanges(changes) {
        if (!changes || !changes.length) return '';
        var parts = [];
        for (var i = 0; i < changes.length; i++) {
            var c = changes[i] || {};
            var field = c.field || '';
            var ov = c.oldValue == null ? '' : String(c.oldValue);
            var nv = c.newValue == null ? '' : String(c.newValue);
            parts.push(field + ': ' + ov + ' -> ' + nv);
        }
        return parts.join(' | ');
    }

    function formatPht(iso) {
        try {
            var d = iso ? new Date(iso) : new Date();
            return new Intl.DateTimeFormat('en-PH', {
                timeZone: 'Asia/Manila',
                year: 'numeric',
                month: '2-digit',
                day: '2-digit',
                hour: '2-digit',
                minute: '2-digit',
                second: '2-digit',
                hour12: true
            }).format(d);
        } catch (e) {
            return iso || new Date().toISOString();
        }
    }

    function exportAuditToDelimited(format, entries) {
        var delimiter = format === 'tsv' ? '\t' : ',';
        var extension = format === 'tsv' ? 'tsv' : 'csv';

        var headers = ['TIME (PHT)', 'USER', 'ACTION', 'MODULE', 'RECORD', 'DETAILS', 'CHANGES'];
        var lines = [];
        lines.push(headers.map(function (h) { return window.Utils.escapeDelimited(window.Utils.excelSafeText(h), delimiter); }).join(delimiter));

        for (var i = 0; i < (entries || []).length; i++) {
            var e = entries[i] || {};
            var out = [];
            out.push(window.Utils.escapeDelimited(window.Utils.excelSafeText(e.tsPht || window.Utils.formatPht(e.tsIso)), delimiter));
            out.push(window.Utils.escapeDelimited(window.Utils.excelSafeText(e.user || ''), delimiter));
            out.push(window.Utils.escapeDelimited(window.Utils.excelSafeText(e.action || ''), delimiter));
            out.push(window.Utils.escapeDelimited(window.Utils.excelSafeText(e.module || ''), delimiter));
            out.push(window.Utils.escapeDelimited(window.Utils.excelSafeText(e.recordLabel || e.recordId || ''), delimiter));
            out.push(window.Utils.escapeDelimited(window.Utils.excelSafeText(e.details || ''), delimiter));
            out.push(window.Utils.escapeDelimited(window.Utils.excelSafeText(window.Utils.stringifyChanges(e.changes || [])), delimiter));
            lines.push(out.join(delimiter));
        }

        var content = '\ufeff' + lines.join('\r\n');
        var mime = format === 'tsv' ? 'text/tab-separated-values;charset=utf-8;' : 'text/csv;charset=utf-8;';
        var blob = new Blob([content], { type: mime });
        var url = URL.createObjectURL(blob);

        var d = new Date();
        var yyyy = String(d.getFullYear());
        var mm = String(d.getMonth() + 1).padStart(2, '0');
        var dd = String(d.getDate()).padStart(2, '0');
        var filename = 'sss-audit-trail-' + yyyy + '-' + mm + '-' + dd + '.' + extension;

        var a = document.createElement('a');
        a.href = url;
        a.download = filename;
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(function () { URL.revokeObjectURL(url); }, 0);
    }

    function exportAuditToSpreadsheetXml(entries) {
        var headers = ['TIME (PHT)', 'USER', 'ACTION', 'MODULE', 'RECORD', 'DETAILS', 'CHANGES'];

        var parts = [];
        parts.push('<?xml version="1.0" encoding="UTF-8"?>');
        parts.push('<?mso-application progid="Excel.Sheet"?>');
        parts.push('<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet" xmlns:html="http://www.w3.org/TR/REC-html40">');
        parts.push('<Worksheet ss:Name="Audit">');
        parts.push('<Table>');

        parts.push('<Row>');
        for (var h = 0; h < headers.length; h++) {
            parts.push('<Cell><Data ss:Type="String">' + window.Utils.xmlEscape(headers[h]) + '</Data></Cell>');
        }
        parts.push('</Row>');

        for (var i = 0; i < (entries || []).length; i++) {
            var e = entries[i] || {};
            var row = [
                e.tsPht || window.Utils.formatPht(e.tsIso),
                e.user || '',
                e.action || '',
                e.module || '',
                e.recordLabel || e.recordId || '',
                e.details || '',
                window.Utils.stringifyChanges(e.changes || [])
            ];
            parts.push('<Row>');
            for (var c = 0; c < row.length; c++) {
                parts.push('<Cell><Data ss:Type="String">' + window.Utils.xmlEscape(window.Utils.excelSafeText(row[c] || '')) + '</Data></Cell>');
            }
            parts.push('</Row>');
        }

        parts.push('</Table>');
        parts.push('</Worksheet>');
        parts.push('</Workbook>');

        var xml = parts.join('');
        var blob = new Blob([xml], { type: 'application/vnd.ms-excel;charset=utf-8;' });
        var url = URL.createObjectURL(blob);

        var d = new Date();
        var yyyy = String(d.getFullYear());
        var mm = String(d.getMonth() + 1).padStart(2, '0');
        var dd = String(d.getDate()).padStart(2, '0');
        var filename = 'sss-audit-trail-' + yyyy + '-' + mm + '-' + dd + '.xml';

        var a = document.createElement('a');
        a.href = url;
        a.download = filename;
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(function () { URL.revokeObjectURL(url); }, 0);
    }

    function exportAuditToPdf(entries) {
        var now = new Date();
        var yyyy = String(now.getFullYear());
        var mm = String(now.getMonth() + 1).padStart(2, '0');
        var dd = String(now.getDate()).padStart(2, '0');
        var dateStr = yyyy + '-' + mm + '-' + dd;

        var ths = ['TIME (PHT)', 'USER', 'ACTION', 'MODULE', 'RECORD', 'DETAILS', 'CHANGES'].map(function (h) {
            return '<th>' + window.Utils.htmlEscape(h) + '</th>';
        });

        var bodyRowsHtml = [];
        for (var i = 0; i < (entries || []).length; i++) {
            var e = entries[i] || {};
            var row = [
                e.tsPht || window.Utils.formatPht(e.tsIso),
                e.user || '',
                e.action || '',
                e.module || '',
                e.recordLabel || e.recordId || '',
                e.details || '',
                window.Utils.stringifyChanges(e.changes || [])
            ];
            var tds = [];
            for (var c = 0; c < row.length; c++) {
                tds.push('<td>' + window.Utils.htmlEscape(row[c] || '') + '</td>');
            }
            bodyRowsHtml.push('<tr>' + tds.join('') + '</tr>');
        }

        var html = '';
        html += '<!doctype html><html><head><meta charset="utf-8">';
        html += '<title>Audit Trail - ' + window.Utils.htmlEscape(dateStr) + '</title>';
        html += '<style>body{font-family:Calibri,Arial,sans-serif;color:#000;margin:16px;} table{width:100%;border-collapse:collapse;font-size:11pt;table-layout:fixed;} th,td{border:1px solid #666;padding:6px 8px;vertical-align:top;word-break:normal;overflow-wrap:break-word;white-space:normal;} th{background:#eee;} thead{display:table-header-group;}</style>';
        html += '</head><body>';
        html += '<div class="header"><div class="title" style="font-weight:700;font-size:16pt;margin-bottom:8px;">SSS Inventory Audit Trail</div><div class="sub">Export date: ' + window.Utils.htmlEscape(dateStr) + ' | Rows: ' + String((entries || []).length) + '</div></div>';
        html += '<table><thead><tr>' + ths.join('') + '</tr></thead><tbody>' + bodyRowsHtml.join('') + '</tbody></table>';
        html += '<script>window.onload=function(){setTimeout(function(){window.print();},200);};<\/script>';
        html += '</body></html>';

        var win = window.open('', '_blank');
        if (!win) { alert('Popup blocked. Please allow popups to export PDF.'); return; }
        win.document.open();
        win.document.write(html);
        win.document.close();
    }

    window.Exports.exportAuditToDelimited = window.Exports.exportAuditToDelimited || exportAuditToDelimited;
    window.Exports.exportAuditToSpreadsheetXml = window.Exports.exportAuditToSpreadsheetXml || exportAuditToSpreadsheetXml;
    window.Exports.exportAuditToPdf = window.Exports.exportAuditToPdf || exportAuditToPdf;
}());
