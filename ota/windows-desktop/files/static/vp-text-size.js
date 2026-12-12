(function () {
    'use strict';
    if (window.vpTextSize) return;
    var key = 'voip_provisioner_text_size_v1';
    var values = [100, 110, 125, 150];
    var androidApp = Boolean(window.VoipProvisionerAndroid);
    var root = document.documentElement;
    var current = 100;
    var ready = false;
    var controlDefaults = null;

    function normalized(value) {
        value = Number(value);
        return values.indexOf(value) === -1 ? 100 : value;
    }
    function savedSize() {
        try { return normalized(window.localStorage.getItem(key)); }
        catch (_) { return 100; }
    }

    function fontIsAbsolute(value) {
        // Preserve the authored scale hierarchy: em, rem, percentages and inheritance
        // already respond to their parent or root. Do not scale a value twice.
        return /^-?(?:\d+(?:\.\d+)?|\.\d+)(?:px|pt|vw|vh|vmin|vmax)$/i.test(value) ||
            /^(?:clamp|min|max)\([-\d.+*/,\s]*(?:px|pt|vw|vh|vmin|vmax)[-\d.+*/,\sA-Za-z%]*\)$/i.test(value) &&
            !/(?:em|rem|ex|ch|%)/i.test(value);
    }

    function adjust(declaration) {
        if (!declaration) return;
        ['font-size', 'line-height'].forEach(function (property) {
            var value = declaration.getPropertyValue(property).trim();
            if (fontIsAbsolute(value)) {
                declaration.setProperty(property, 'calc((' + value + ') * var(--vp-text-scale, 1))',
                    declaration.getPropertyPriority(property));
            }
        });
    }

    function adjustSheet(sheet) {
        if (!sheet) return;
        var rules;
        // Remote stylesheets may not be readable via CSSOM.
        try { rules = sheet.cssRules; } catch (_) { return; }
        if (!rules) return;
        for (var i = 0; i < rules.length; i++) {
            adjust(rules[i].style);
            if (rules[i].styleSheet) adjustSheet(rules[i].styleSheet);
            if (rules[i].cssRules) adjustSheet(rules[i]);
        }
    }

    function inspectElement(element) {
        if (!element || element.nodeType !== 1) return;
        if (element.tagName === 'STYLE' || element.tagName === 'LINK') adjustSheet(element.sheet);
        if (element.hasAttribute('style')) adjust(element.style);
    }
    function inspectTree(node) {
        if (!node || node.nodeType !== 1) return;
        inspectElement(node);
        var list = node.querySelectorAll('style, link[rel="stylesheet"], [style]');
        for (var i = 0; i < list.length; i++) inspectElement(list[i]);
    }

    function startScaling() {
        if (ready || androidApp) return;
        ready = true;
        var defaults = document.createElement('style');
        // Qt WebEngine in Windows can ignore :where(), leaving the default text
        // (such as labels and tab buttons) unchanged even when pixels were scaled.
        defaults.textContent = 'html{font-size:calc(100% * var(--vp-text-scale,1))}';
        document.head.insertBefore(defaults, document.head.firstChild);
        // Controls with no author-defined font use a browser default instead of
        // inheriting. Give those controls a scalable baseline below authored rules.
        controlDefaults = document.createElement('style');
        document.head.insertBefore(controlDefaults, defaults.nextSibling);
        Array.prototype.forEach.call(document.styleSheets, adjustSheet);
        inspectTree(root);
        var observer = new MutationObserver(function (records) {
            records.forEach(function (record) {
                if (record.type === 'attributes') inspectElement(record.target);
                else if (record.type === 'characterData') inspectElement(record.target.parentElement);
                else {
                    if (record.target.tagName === 'STYLE') inspectElement(record.target);
                    Array.prototype.forEach.call(record.addedNodes, inspectTree);
                }
            });
        });
        observer.observe(root, {subtree:true,childList:true,characterData:true,attributes:true,attributeFilter:['style']});
        document.addEventListener('load', function (event) {
            if (event.target.tagName === 'LINK') inspectElement(event.target);
        }, true);
    }

    function apply(value, persist) {
        current = androidApp ? 100 : normalized(value);
        if (!androidApp) {
            if (current !== 100) startScaling();
            root.style.setProperty('--vp-text-scale', String(current / 100));
            if (controlDefaults) {
                var controlRule = current === 100 ? '' :
                    'button,input,select,textarea,option,optgroup{font-size:calc(13.333333px * var(--vp-text-scale,1))}';
                if (controlDefaults.textContent !== controlRule) controlDefaults.textContent = controlRule;
            }
            if (current !== 100) root.setAttribute('data-vp-text-enlarged', '');
            else root.removeAttribute('data-vp-text-enlarged');
            if (persist) try { window.localStorage.setItem(key, String(current)); } catch (_) {}
        }
        var control = document.getElementById('vpTextSizeValue');
        if (control) control.value = String(current);
        window.dispatchEvent(new CustomEvent('vp-text-size-changed', {detail:current}));
    }

    window.vpTextSize = {percent:function () { return current; }, isSystem:androidApp};
    function init() {
        var control = document.getElementById('vpTextSizeValue');
        var desktop = document.getElementById('vpTextSizeDesktop');
        var mobile = document.getElementById('vpTextSizeSystem');
        if (desktop) desktop.hidden = androidApp;
        if (mobile) mobile.hidden = !androidApp;
        if (control && !androidApp) {
            control.addEventListener('change', function () { apply(control.value, true); });
        }
        apply(savedSize(), false);
    }
    window.addEventListener('storage', function (event) {
        if (!androidApp && event.key === key) apply(event.newValue, false);
    });
    window.addEventListener('pageshow', function (event) {
        if (event.persisted && !androidApp) apply(savedSize(), false);
    });
    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
    else init();
})();
