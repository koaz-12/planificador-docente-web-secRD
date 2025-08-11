(function(global, factory) {
  typeof exports === "object" && typeof module !== "undefined"
    ? (module.exports = factory())
    : typeof define === "function" && define.amd
    ? define(factory)
    : ((global = global || self), (global.HtmlModule = factory()));
})(this, function() {
  "use strict";

  function _defineProperty(obj, key, value) {
    if (key in obj) {
      Object.defineProperty(obj, key, {
        value: value,
        enumerable: true,
        configurable: true,
        writable: true,
      });
    } else {
      obj[key] = value;
    }

    return obj;
  }

  function ownKeys(object, enumerableOnly) {
    var keys = Object.keys(object);

    if (Object.getOwnPropertySymbols) {
      var symbols = Object.getOwnPropertySymbols(object);
      if (enumerableOnly)
        symbols = symbols.filter(function(sym) {
          return Object.getOwnPropertyDescriptor(object, sym).enumerable;
        });
      keys.push.apply(keys, symbols);
    }

    return keys;
  }

  function _objectSpread2(target) {
    for (var i = 1; i < arguments.length; i++) {
      var source = arguments[i] != null ? arguments[i] : {};

      if (i % 2) {
        ownKeys(Object(source), true).forEach(function(key) {
          _defineProperty(target, key, source[key]);
        });
      } else if (Object.getOwnPropertyDescriptors) {
        Object.defineProperties(
          target,
          Object.getOwnPropertyDescriptors(source)
        );
      } else {
        ownKeys(Object(source)).forEach(function(key) {
          Object.defineProperty(
            target,
            key,
            Object.getOwnPropertyDescriptor(source, key)
          );
        });
      }
    }

    return target;
  }

  function last(a) {
    return a[a.length - 1];
  }

  function isObject(o) {
    return typeof o === "object" && o !== null;
  }

  function has(object, key) {
    return Object.prototype.hasOwnProperty.call(object, key);
  }

  var W = "w",
    T = "t",
    R = "r",
    P = "p",
    BR = "br",
    TAB = "tab",
    RPR = "rPr",
    PRPR = "pPr",
    TEXT = "text",
    VALUE = "value",
    XMLNS = "xmlns",
    HYPERLINK = "hyperlink";
  var W_T = W + ":" + T;
  var W_R = W + ":" + R;
  var W_P = W + ":" + P;
  var W_BR = W + ":" + BR;
  var W_TAB = W + ":" + TAB;
  var W_RPR = W + ":" + RPR;
  var W_PRPR = W + ":" + PRPR;
  var XMLNS_W = XMLNS + ":" + W;
  var W_HYPERLINK = W + ":" + HYPERLINK;

  function createText(text) {
    var TTT = "w:t";
    var obj = {};
    obj[TTT] = {
      _attr: {
        "xml:space": "preserve",
      },
      _text: text,
    };
    return obj;
  }

  function getSingleAttribute(part, key) {
    var arg = key.split(":");
    var namespace = null;
    var tagName = key;

    if (arg.length > 1) {
      namespace = arg[0];
      tagName = arg[1];
    }

    if (!part || !part.attr) {
      return null;
    }

    if (namespace) {
      if (!part.attr[namespace] || part.attr[namespace][tagName] === undefined) {
        return null;
      }

      return part.attr[namespace][tagName];
    }

    if (part.attr[tagName] === undefined) {
      return null;
    }

    return part.attr[tagName];
  }

  function addParagraphStyle(pPr, style) {
    if (style) {
      var pStyle = {
        _attr: {
          "w:val": style,
        },
      };

      if (!pPr["w:pStyle"]) {
        pPr["w:pStyle"] = pStyle;
      }
    }

    return pPr;
  }

  function addRunStyle(rPr, style) {
    if (style) {
      var rStyle = {
        _attr: {
          "w:val": style,
        },
      };

      if (!rPr["w:rStyle"]) {
        rPr["w:rStyle"] = rStyle;
      }
    }

    return rPr;
  }

  function addTableStyle(tPr, style) {
    if (style) {
      var tStyle = {
        _attr: {
          "w:val": style,
        },
      };

      if (!tPr["w:tblStyle"]) {
        tPr["w:tblStyle"] = tStyle;
      }
    }

    return tPr;
  }

  function addNumbering(pPr, numId, ilvl) {
    if (numId) {
      var numPr = {
        "w:ilvl": {
          _attr: {
            "w:val": ilvl,
          },
        },
        "w:numId": {
          _attr: {
            "w:val": numId,
          },
        },
      };

      if (!pPr["w:numPr"]) {
        pPr["w:numPr"] = numPr;
      }
    }

    return pPr;
  }

  function addList(pPr, list) {
    return addNumbering(pPr, list.numId, list.ilvl);
  }

  function getList(pPr) {
    var result = {};
    var numPr = pPr ? pPr["w:numPr"] : null;
    var ilvl = numPr ? numPr["w:ilvl"] : null;
    var numId = numPr ? numPr["w:numId"] : null;

    if (ilvl) {
      result.ilvl = getSingleAttribute(ilvl, "w:val");
    }

    if (numId) {
      result.numId = getSingleAttribute(numId, "w:val");
    }

    return result;
  }

  var styleMap = {
    color: "color",
    backgroundColor: "highlight",
    "font-size": "sz",
    "font-weight": "b",
    "font-family": "font",
    "text-align": "align",
    "text-decoration": "u",
  };

  function toDocxStyle(style) {
    var result = {};
    Object.keys(style).forEach(function(key) {
      if (styleMap[key]) {
        result[styleMap[key]] = style[key];
      }
    });
    return result;
  }

  function parseStyle(style) {
    if (!style) return {};
    var properties = style.split(";");
    var result = {};
    properties.forEach(function(property) {
      var parts = property.split(":");

      if (parts.length === 2) {
        result[parts[0].trim()] = parts[1].trim();
      }
    });
    return toDocxStyle(result);
  }

  var style = {
    parse: parseStyle,
  };

  var HTMLParser = (function() {
    "use strict";

    function process(options) {
      return new HTMLParser(options);
    }

    function HTMLParser(options) {
      var self = this,
        parseSelfClosing =
          options.parseSelfClosing == undefined
            ? true
            : options.parseSelfClosing;
      var hooks = (this.hooks = options.hooks || {});
      var pos = 0;
      var parsing = true;

      this.parse = function(html) {
        parsing = true;
        pos = 0;

        while (parsing) {
          var next = html.indexOf("<", pos);

          if (next !== pos) {
            var text = html.substring(pos, next);
            hooks.text && hooks.text(text);
          }

          if (next === -1) {
            parsing = false;
            break;
          }

          var tag = this.parseTag(html, next);
          if (!tag) continue;
          if (tag.close) hooks.close && hooks.close(tag.name, tag.attrs);
          else hooks.open && hooks.open(tag.name, tag.attrs);
          if (parseSelfClosing && tag.selfClose)
            hooks.close && hooks.close(tag.name, tag.attrs);
          pos = tag.position;
        }
      };

      this.parseTag = function(html, next) {
        var len = html.length;

        if (next < 0 || next >= len) {
          return null;
        }

        var start = next + 1;

        if (start < 0 || start >= len) {
          return null;
        }

        var end = html.indexOf(">", start);
        var isClosed = false;

        if (end < 0 || end >= len) {
          parsing = false;
          return null;
        }

        if (html.charAt(start) === "/") {
          isClosed = true;
          start++;
        }

        var tagNameContent = this.parseTagName(html, start);
        if (!tagNameContent) return null;
        var result = {
          name: tagNameContent.name,
          attrs: {},
          close: isClosed,
          selfClose: false,
          position: end + 1,
        };
        if (tagNameContent.pos >= end) return result;
        var attrsContent = this.parseAttrs(html, tagNameContent.pos, end);
        if (!attrsContent) return result;
        result.attrs = attrsContent.attrs;
        result.position = end + 1;
        result.selfClose = attrsContent.selfClose;
        return result;
      };

      this.parseTagName = function(html, start) {
        var len = html.length;

        if (start < 0 || start >= len) {
          return null;
        }

        var i = start,
          name = "";

        while (i < len) {
          var char = html.charAt(i);

          if (char === " " || char === ">" || char === "/") {
            break;
          }

          name += char;
          i++;
        }

        return {
          name: name,
          pos: i,
        };
      };

      this.parseAttrs = function(html, start, end) {
        var len = html.length;

        if (start < 0 || start >= len || end <= start) {
          return null;
        }

        var attrs = {},
          i = start,
          selfClose = false;

        while (i < end) {
          var char = html.charAt(i);
          i++;

          if (char === " " || char === "  ") {
            continue;
          }

          if (char === "/") {
            selfClose = true;
            continue;
          }

          i--;
          var attr = this.parseAttr(html, i, end);

          if (attr) {
            attrs[attr.name] = attr.value;
            i = attr.pos;
          } else {
            i++;
          }
        }

        return {
          attrs: attrs,
          selfClose: selfClose,
        };
      };

      this.parseAttr = function(html, start, end) {
        var nameToken = this.parseToken(html, start, end);
        var name = nameToken.name;
        var i = nameToken.pos;
        var eqToken = this.parseToken(html, i, end, "=");

        if (!eqToken.name) {
          return {
            name: name,
            value: true,
            pos: i,
          };
        }

        i = eqToken.pos;
        var valueToken = this.parseToken(html, i, end);
        return {
          name: name,
          value: valueToken.name,
          pos: valueToken.pos,
        };
      };

      this.parseToken = function(html, start, end, sep) {
        var i = start,
          token = "",
          first = "",
          quote = false;

        while (i < end) {
          var char = html.charAt(i);

          if (sep && char === sep && !quote) {
            return {
              name: token,
              pos: i + 1,
            };
          }

          if (!first) {
            first = char;

            if (first === " " || first === "  ") {
              start++;
              i++;
              first = "";
              continue;
            }

            if (first === "'" || first === '"') {
              quote = true;
            }
          } else {
            if (quote && char === first) {
              return {
                name: token,
                pos: i + 1,
              };
            }
          }

          token += char;
          i++;
        }

        return {
          name: token,
          pos: i,
        };
      };
    }

    return {
      process: process,
      HTMLParser: HTMLParser,
    };
  })();

  function isDefined(v) {
    return v !== undefined && v !== null;
  }
  /*
  This function is used to convert style values to docx values
  */


  var convert = {
    val: function val(v) {
      if (typeof v === "number") {
        return Math.round(v);
      }

      var match = v.match(/^([0-9.]+)(pt|px|cm|mm|in)?$/);

      if (match) {
        var value = parseFloat(match[1]);
        var unit = match[2];
        var dxa;

        switch (unit) {
          case "pt":
            dxa = value * 20;
            break;

          case "px":
            dxa = (value * 9525 * 12.7) / 1.3333;
            break;

          case "cm":
            dxa = value * 567;
            break;

          case "mm":
            dxa = value * 56.7;
            break;

          case "in":
            dxa = value * 1440;
            break;

          default:
            dxa = value;
        }

        return Math.round(dxa);
      }
    },
    color: function color(v) {
      return v.replace("#", "");
    },
    b: function b(v) {
      return v === "bold" ? true : false;
    },
    i: function i(v) {
      return v === "italic" ? true : false;
    },
    u: function u(v) {
      if (v === "underline") {
        return {
          type: "single",
        };
      }

      return false;
    },
    strike: function strike(v) {
      return v === "line-through" ? true : false;
    },
    align: function align(v) {
      var map = {
        left: "left",
        center: "center",
        right: "right",
        justify: "both",
      };
      return map[v] ? map[v] : undefined;
    },
    font: function font(v) {
      return v;
    },
    sz: function sz(v) {
      if (isDefined(v)) {
        return this.val(v) * 2;
      }
    },
    highlight: function highlight(v) {
      return v;
    },
    spacing: function spacing(v) {
      if (isDefined(v)) {
        return this.val(v);
      }
    },
    line: function line(v) {
      return this.val(v);
    },
    hanging: function hanging(v) {
      return this.val(v);
    },
    firstLine: function firstLine(v) {
      return this.val(v);
    },
  };

  function findClosingTag(lexed, i) {
    var tag = lexed[i];
    var level = 1;

    for (var j = i + 1; j < lexed.length; j++) {
      var current = lexed[j];

      if (current.tag === tag.tag) {
        if (current.close) {
          level--;
        } else {
          level++;
        }
      }

      if (level === 0) {
        return j;
      }
    }
  }

  function addChildren(lexed) {
    var result = [];
    var i = 0;

    while (i < lexed.length) {
      var tag = lexed[i];
      var j = i;

      if (!tag.close) {
        var end = findClosingTag(lexed, i);

        if (end) {
          tag.children = addChildren(lexed.slice(i + 1, end));
          j = end;
        }
      }

      result.push(tag);
      i = j + 1;
    }

    return result;
  }

  function group(lexed) {
    var result = [];
    var i = 0;

    while (i < lexed.length) {
      var tag = lexed[i];
      var j = i;

      if (!tag.close) {
        var end = findClosingTag(lexed, i);

        if (end) {
          tag.children = addChildren(lexed.slice(i + 1, end));
          j = end;
        }
      }

      result.push(tag);
      i = j + 1;
    }

    return result;
  }

  var styleDefaults = {
    b: false,
    i: false,
    u: false,
    strike: false,
    highlight: false,
  };
  var paragraphDefaults = {
    align: "left",
  };

  function postparse(chunks, options) {
    var result = [];
    var pPr = _objectSpread2({}, paragraphDefaults);

    var rPr = _objectSpread2({}, styleDefaults);

    var inParagraph = false;
    var lists = options.lists;
    var level = 0;
    var inLink = false;
    var link = "";
    chunks.forEach(function(chunk) {
      var tag = chunk.tag;
      var close = chunk.close;

      if (tag === "a") {
        if (!close) {
          inLink = true;
          link = chunk.attrs.href;
        } else {
          inLink = false;
        }
      }

      if (tag === "ul") {
        if (!close) {
          level++;
        } else {
          level--;
        }

        return;
      }

      if (tag === "li") {
        if (!close) {
          var list = lists.find(function(l) {
            return l.level === level;
          });
          pPr.list = {
            id: list.id,
            level: level - 1,
          };
        } else {
          delete pPr.list;
        }

        return;
      }

      var s = style.parse(chunk.attrs ? chunk.attrs.style : "");
      Object.assign(pPr, s);
      Object.assign(rPr, s);
      Object.assign(rPr, chunk.attrs);
      var current;

      if (
        ["p", "h1", "h2", "h3", "h4", "h5", "h6"].indexOf(tag) !== -1 &&
        !inParagraph
      ) {
        if (!close) {
          inParagraph = true;
          current = {
            type: "paragraph",
            props: pPr,
            children: [],
          };
          result.push(current);
        }
      } else if (
        ["p", "h1", "h2", "h3", "h4", "h5", "h6"].indexOf(tag) !== -1
      ) {
        if (close) {
          inParagraph = false;
          pPr = _objectSpread2({}, paragraphDefaults);
        }
      }

      if (chunk.type === "text" && !inParagraph) {
        current = {
          type: "paragraph",
          props: {},
          children: [],
        };
        result.push(current);
        var run = {
          type: "run",
          props: {},
          children: [
            {
              type: "text",
              value: chunk.value,
            },
          ],
        };
        current.children.push(run);
      } else if (chunk.type === "text") {
        var _run = {
          type: "run",
          props: rPr,
          children: [
            {
              type: "text",
              value: chunk.value,
            },
          ],
        };

        if (inLink) {
          _run.link = link;
        }

        last(result).children.push(_run);
      }

      if (["b", "strong"].indexOf(tag) !== -1) {
        if (!close) {
          rPr.b = true;
        } else {
          rPr.b = styleDefaults.b;
        }
      }

      if (["i", "em"].indexOf(tag) !== -1) {
        if (!close) {
          rPr.i = true;
        } else {
          rPr.i = styleDefaults.i;
        }
      }

      if (tag === "u") {
        if (!close) {
          rPr.u = true;
        } else {
          rPr.u = styleDefaults.u;
        }
      }

      if (["del", "s", "strike"].indexOf(tag) !== -1) {
        if (!close) {
          rPr.strike = true;
        } else {
          rPr.strike = styleDefaults.strike;
        }
      }

      if (tag === "mark") {
        if (!close) {
          rPr.highlight = true;
        } else {
          rPr.highlight = styleDefaults.highlight;
        }
      }

      if (tag === "br") {
        last(result).children.push({
          type: "lineBreak",
        });
      }

      if (tag === "table") {
        result.push({
          type: "table",
          children: chunk.children ? postparse(chunk.children, options) : [],
        });
      }

      if (tag === "tr") {
        result.push({
          type: "table-row",
          children: chunk.children ? postparse(chunk.children, options) : [],
        });
      }

      if (["td", "th"].indexOf(tag) !== -1) {
        result.push({
          type: "table-cell",
          children: chunk.children ? postparse(chunk.children, options) : [],
        });
      }
    });
    return result;
  }

  function Docx(options) {
    this.options = options || {};
    var pStyle = options.pStyle;
    var rStyle = options.rStyle;
    var tStyle = options.tStyle;
    var pPr = options.pPr || {};
    var rPr = options.rPr || {};
    var tPr = options.tPr || {};

    if (pStyle) {
      addParagraphStyle(pPr, pStyle);
    }

    if (rStyle) {
      addRunStyle(rPr, rStyle);
    }

    if (tStyle) {
      addTableStyle(tPr, tStyle);
    }

    this.doc = {
      "w:p": pPr,
      "w:r": rPr,
      "w:tbl": tPr,
    };
  }

  Docx.prototype.toXml = function(parsed) {
    var self = this;
    var result = [];
    parsed.forEach(function(part) {
      if (part.type === "paragraph") {
        var p = self.p(part);
        result.push(p);
      }

      if (part.type === "table") {
        var t = self.tbl(part.children);
        result.push(t);
      }
    });
    return result;
  };

  Docx.prototype.p = function(part) {
    var self = this;
    var pPr = this.doc["w:p"];
    var p = {
      "w:pPr": pPr,
    };
    var result = {
      "w:p": [p],
    };
    part.children.forEach(function(child) {
      if (child.type === "run") {
        var r = self.r(child);
        p["w:p"].push(r);
      }

      if (child.type === "lineBreak") {
        var _r = self.br();

        p["w:p"].push(_r);
      }
    });
    return result;
  };

  Docx.prototype.r = function(part) {
    var rPr = this.doc["w:r"];
    var r = {
      "w:rPr": rPr,
    };

    if (part.props.b) {
      r["w:rPr"]["w:b"] = {};
    }

    if (part.props.i) {
      r["w:rPr"]["w:i"] = {};
    }

    if (part.props.u) {
      r["w:rPr"]["w:u"] = {
        "w:val": "single",
      };
    }

    if (part.props.strike) {
      r["w:rPr"]["w:strike"] = {};
    }



    if (part.props.highlight) {
      r["w:rPr"]["w:highlight"] = {
        "w:val": "yellow",
      };
    }

    if (part.props.sz) {
      r["w:rPr"]["w:sz"] = {
        "w:val": part.props.sz,
      };
    }

    if (part.props.color) {
      r["w:rPr"]["w:color"] = {
        "w:val": part.props.color,
      };
    }

    var result = {
      "w:r": [r],
    };
    part.children.forEach(function(child) {
      if (child.type === "text") {
        var t = createText(child.value);
        r["w:r"].push(t);
      }
    });
    return result;
  };

  Docx.prototype.br = function() {
    return {
      "w:r": {
        "w:br": {},
      },
    };
  };

  Docx.prototype.tbl = function(part) {
    var self = this;
    var t = {
      "w:tblPr": this.doc["w:tbl"],
      "w:tblGrid": {
        "w:gridCol": [],
      },
    };
    var result = {
      "w:tbl": [t],
    };
    part.forEach(function(child) {
      if (child.type === "table-row") {
        var tr = self.tr(child.children);
        t["w:tbl"].push(tr);
      }
    });
    return result;
  };

  Docx.prototype.tr = function(part) {
    var self = this;
    var t = {
      "w:trPr": {},
    };
    var result = {
      "w:tr": [t],
    };
    part.forEach(function(child) {
      if (child.type === "table-cell") {
        var tc = self.tc(child.children);
        t["w:tr"].push(tc);
      }
    });
    return result;
  };

  Docx.prototype.tc = function(part) {
    var self = this;
    var t = {
      "w:tcPr": {},
    };
    var result = {
      "w:tc": [t],
    };
    part.forEach(function(child) {
      if (child.type === "paragraph") {
        var p = self.p(child);
        t["w:tc"].push(p);
      }
    });
    return result;
  };

  var HtmlModule = /*#__PURE__*/ (function() {
    function HtmlModule(options) {
      this.name = "HtmlModule";
      this.options = options || {};
      this.supportedOLs = 10;
      this.supportedULs = 10;
    }

    var _proto = HtmlModule.prototype;

    _proto.clone = function clone() {
      return new HtmlModule(this.options);
    };

    _proto.set = function set(options) {
      if (options.Lexer) {
        this.Lexer = options.Lexer;
      }

      if (options.zip) {
        this.zip = options.zip;
      }
    };

    _proto.render = function render(part, options) {
      var _this = this;

      if (part.type === "placeholder" && part.module === this.name) {
        var _options$scopeManager;

        var tag = part.value;
        var scope =
          options === null || options === void 0
            ? void 0
            : (_options$scopeManager = options.scopeManager) === null ||
              _options$scopeManager === void 0
            ? void 0
            : _options$scopeManager.scopeList[
                (options === null || options === void 0
                  ? void 0
                  : options.scopeManager.scopeList.length) - 1
              ];
        var a = options.scopeManager.getValue(tag, {
          scope: scope,
        });

        if (a == null) {
          return {
            value: "",
          };
        }

        var match = a.match(/<p\s?.*?>/);
        var pStyle = "";

        if (match) {
          var sx = sxml$1.parse(match[0]);
          var style = sx.style;

          if (style) {
            pStyle = this.styles.find(function(s) {
              return s.name === style;
            }).id;
          }
        }

        return str2xml(a).then(function(lexed) {
          var grouped = group(lexed);
          var lists = _this.options.lists || [
            {
              level: 1,
              id: 2,
            },
            {
              level: 2,
              id: 3,
            },
          ];
          var postparsed = postparse(grouped, {
            lists: lists,
          });
          var docx = new Docx({
            pStyle: pStyle,
          });
          var wXml = docx.toXml(postparsed);
          return {
            value: wXml,
          };
        });
      }
    };

    _proto.postparse = function postparse(parsed) {
      var _this2 = this;

      return parsed.reduce(function(newParsed, part) {
        if (part.type === "placeholder" && part.value.indexOf("{@") === 0) {
          part.module = _this2.name;
          part.value = part.value.substr(2, part.value.length - 3);
        }

        return newParsed.concat(part);
      }, []);
    };

    return HtmlModule;
  })();

  return HtmlModule;
});