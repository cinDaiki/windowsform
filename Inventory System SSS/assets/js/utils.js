(function(){
    window.Utils = window.Utils || {};

    function normalize(value) {
        return (value || '').toLowerCase().trim();
    }

    function escapeDelimited(value, delimiter, alwaysQuote) {
        var s = value == null ? '' : String(value);
        var del = delimiter;
        var delClass = del === '\t' ? '\\t' : del.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
        var pattern = new RegExp('["\\n\\r' + delClass + ']');
        var needsQuotes = !!alwaysQuote || pattern.test(s) || /^\s|\s$/.test(s);
        s = s.replace(/"/g, '""');
        return needsQuotes ? '"' + s + '"' : s;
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

    window.Utils.normalize = window.Utils.normalize || normalize;
    window.Utils.escapeDelimited = window.Utils.escapeDelimited || escapeDelimited;
    window.Utils.excelSafeText = window.Utils.excelSafeText || excelSafeText;
    window.Utils.xmlEscape = window.Utils.xmlEscape || xmlEscape;
    window.Utils.htmlEscape = window.Utils.htmlEscape || htmlEscape;
    window.Utils.formatPht = window.Utils.formatPht || formatPht;
    window.Utils.stringifyChanges = window.Utils.stringifyChanges || stringifyChanges;
}());
