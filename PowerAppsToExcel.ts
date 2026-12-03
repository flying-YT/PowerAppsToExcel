/**
 * PowerAppsToExcel
 * Power Apps（キャンバスアプリ）のエクスポートに含まれる *.pa.yaml を解析し、
 * 画面ごとのシートにコントロールとプロパティ（数式）を出力する Office Script。
 *
 * 使い方（概要）
 *   1. 「YAML」シートの A 列に Src フォルダ内の *.pa.yaml の内容を貼り付ける
 *      （1ファイル1セルでも、1行1セルでも可。複数ファイルは続けて貼り付けてOK）
 *   2. このスクリプトを実行する
 */

// ---------------------------------------------------------------------------
// 定数
// ---------------------------------------------------------------------------
const INPUT_SHEET = "YAML";
const SHEET_OVERVIEW = "アプリ概要";
const SHEET_CONTROLS = "コントロール一覧";
const SHEET_EVENTS = "処理一覧";
const SHEET_REFS = "変数・参照一覧";
const SCREEN_PREFIX = "画面_";
const COMPONENT_PREFIX = "部品_";

const COLOR_HEADER = "#4F818D";
const COLOR_SECTION = "#DDEBF7";
const COLOR_CONTROL_ROW = "#F2F2F2";
const COLOR_EVENT = "#FFF2CC";
const COLOR_DEPTH = ["#FFFFFF", "#E2EFDA", "#FCE4D6", "#EDE7F6", "#DDEBF7"];

const MAX_CELL = 32000; // Excel のセル上限 32,767 文字に余裕を持たせる
const WRITE_CHUNK = 500; // setValues 1回あたりの行数

// ---------------------------------------------------------------------------
// 型定義
// ---------------------------------------------------------------------------
type YamlValue = string | YamlValue[] | YamlMap | null;
interface YamlMap {
    [key: string]: YamlValue;
}

interface ControlInfo {
    no: number;
    name: string;
    controlType: string;
    variant: string;
    group: string;
    depth: number;
    path: string;
    parentName: string;
    properties: [string, string][];
    attributes: [string, string][];
}

interface ScreenInfo {
    name: string;
    kind: "screen" | "component";
    sheetName: string;
    properties: [string, string][];
    customProperties: [string, string][];
    controls: ControlInfo[];
}

interface FormulaLocation {
    screen: string;
    control: string;
    property: string;
    formula: string;
}

type CellValue = string | number;

// ---------------------------------------------------------------------------
// YAML パーサー（pa.yaml で使われるサブセット向け）
// ---------------------------------------------------------------------------
class YamlParser {
    private lines: string[];
    private pos: number = 0;

    constructor(text: string) {
        this.lines = text.replace(/\r\n?/g, "\n").replace(/\t/g, "    ").split("\n");
    }

    parse(): YamlMap {
        const root: YamlMap = {};
        let guard = 0;
        while (this.skipInsignificant() && guard < 100000) {
            guard++;
            const ind = this.indentOf(this.lines[this.pos]);
            const node = this.parseNode(ind);
            if (node && typeof node === "object" && !Array.isArray(node)) {
                mergeMap(root, node);
            } else {
                this.pos++; // トップレベルにマップ以外が来た場合は読み飛ばす
            }
        }
        return root;
    }

    /** 空行・コメント・文書区切りを読み飛ばす。読み込む行が残っていれば true */
    private skipInsignificant(): boolean {
        while (this.pos < this.lines.length) {
            const t = this.lines[this.pos].trim();
            if (t === "" || t.startsWith("#") || t === "---" || t === "...") {
                this.pos++;
                continue;
            }
            return true;
        }
        return false;
    }

    private indentOf(line: string): number {
        let i = 0;
        while (i < line.length && line[i] === " ") i++;
        return i;
    }

    private isSeqLine(line: string): boolean {
        const t = line.trim();
        return t === "-" || t.startsWith("- ");
    }

    private parseNode(ind: number): YamlValue {
        if (!this.skipInsignificant()) return null;
        const line = this.lines[this.pos];
        if (this.isSeqLine(line)) return this.parseSeq(this.indentOf(line));
        return this.parseMap(ind);
    }

    private parseSeq(ind: number): YamlValue[] {
        const items: YamlValue[] = [];
        while (this.skipInsignificant()) {
            const line = this.lines[this.pos];
            const lineInd = this.indentOf(line);
            if (lineInd !== ind || !this.isSeqLine(line)) break;
            const afterDash = line.substring(ind + 1);
            const content = afterDash.trim();
            if (content === "") {
                this.pos++;
                items.push(this.parseNode(ind + 1));
                continue;
            }
            const contentCol = ind + 1 + this.indentOf(afterDash);
            if (this.findKeySeparator(content) >= 0 || this.isSeqLine(content)) {
                // "- Key: value" → 行を書き換えてネストしたマップ/シーケンスとして解析
                this.lines[this.pos] = " ".repeat(contentCol) + content;
                items.push(this.parseNode(contentCol));
            } else {
                this.pos++;
                items.push(unquote(content));
            }
        }
        return items;
    }

    private parseMap(ind: number): YamlMap {
        const map: YamlMap = {};
        while (this.skipInsignificant()) {
            const line = this.lines[this.pos];
            const lineInd = this.indentOf(line);
            if (lineInd !== ind || this.isSeqLine(line)) break;
            const content = line.substring(ind);
            const sep = this.findKeySeparator(content);
            if (sep < 0) {
                // キーとして解釈できない行は読み飛ばす
                this.pos++;
                continue;
            }
            const key = unquote(content.substring(0, sep).trim());
            const rest = content.substring(sep + 1).trim();
            this.pos++;
            let value: YamlValue;
            if (rest === "") {
                if (this.skipInsignificant()) {
                    const next = this.lines[this.pos];
                    const nextInd = this.indentOf(next);
                    if (nextInd > ind || (nextInd === ind && this.isSeqLine(next))) {
                        value = this.parseNode(nextInd);
                    } else {
                        value = "";
                    }
                } else {
                    value = "";
                }
            } else if (/^[|>][+-]?[0-9]?\s*(#.*)?$/.test(rest)) {
                value = this.parseBlockScalar(ind, rest);
            } else {
                value = unquote(rest);
            }
            if (key in map) {
                const existing = map[key];
                if (isMap(existing) && isMap(value)) {
                    mergeMap(existing, value);
                } else if (Array.isArray(existing) && Array.isArray(value)) {
                    map[key] = existing.concat(value);
                } else {
                    map[key] = value;
                }
            } else {
                map[key] = value;
            }
        }
        return map;
    }

    /** "key: value" の区切り（コロン）の位置を返す。キーでなければ -1 */
    private findKeySeparator(content: string): number {
        if (content.startsWith('"') || content.startsWith("'")) {
            const q = content[0];
            let i = 1;
            while (i < content.length) {
                if (content[i] === q) {
                    if (q === "'" && content[i + 1] === "'") { i += 2; continue; }
                    break;
                }
                if (q === '"' && content[i] === "\\") i++;
                i++;
            }
            const after = i + 1;
            if (content[after] === ":" && (after + 1 >= content.length || content[after + 1] === " ")) return after;
            return -1;
        }
        // 値が "=" で始まる式の中の ": " を誤検出しないよう、最初の ": " / 末尾 ":" を採用
        const idx = content.indexOf(": ");
        if (idx > 0) return idx;
        if (content.endsWith(":") && content.length > 1) return content.length - 1;
        return -1;
    }

    private parseBlockScalar(ind: number, header: string): string {
        const folded = header.startsWith(">");
        const chomp = header.indexOf("-") >= 0 ? "strip" : header.indexOf("+") >= 0 ? "keep" : "clip";
        const collected: string[] = [];
        let blockInd = -1;
        while (this.pos < this.lines.length) {
            const line = this.lines[this.pos];
            if (line.trim() === "") {
                collected.push("");
                this.pos++;
                continue;
            }
            const li = this.indentOf(line);
            if (li <= ind) break;
            if (blockInd < 0) blockInd = li;
            if (li < blockInd) break;
            collected.push(line.substring(blockInd));
            this.pos++;
        }
        // 末尾の空行処理
        let trailing = 0;
        while (collected.length > 0 && collected[collected.length - 1] === "") {
            collected.pop();
            trailing++;
        }
        // 設計書用途では末尾の改行は不要なため、clip も strip と同様に扱う
        const text = folded ? collected.join(" ") : collected.join("\n");
        return chomp === "keep" ? text + "\n".repeat(trailing) : text;
    }
}

function isMap(v: YamlValue | undefined): v is YamlMap {
    return v !== null && v !== undefined && typeof v === "object" && !Array.isArray(v);
}

function mergeMap(target: YamlMap, src: YamlMap): void {
    for (const k of Object.keys(src)) {
        const a = target[k];
        const b = src[k];
        if (isMap(a) && isMap(b)) {
            mergeMap(a, b);
        } else if (Array.isArray(a) && Array.isArray(b)) {
            target[k] = a.concat(b);
        } else {
            target[k] = b;
        }
    }
}

function unquote(s: string): string {
    const t = s.trim();
    if (t.length >= 2 && t.startsWith('"') && t.endsWith('"')) {
        return t.substring(1, t.length - 1)
            .replace(/\\n/g, "\n").replace(/\\t/g, "\t").replace(/\\"/g, '"').replace(/\\\\/g, "\\");
    }
    if (t.length >= 2 && t.startsWith("'") && t.endsWith("'")) {
        return t.substring(1, t.length - 1).replace(/''/g, "'");
    }
    return t;
}

function asString(v: YamlValue | undefined): string {
    if (v === null || v === undefined) return "";
    if (typeof v === "string") return v;
    return JSON.stringify(v, null, 2);
}

function asPairs(v: YamlValue | undefined): [string, string][] {
    if (!isMap(v)) return [];
    return Object.keys(v).map((k): [string, string] => [k, asString(v[k])]);
}

// ---------------------------------------------------------------------------
// アプリ構造の抽出
// ---------------------------------------------------------------------------
function extractControls(children: YamlValue | undefined, depth: number, parentPath: string, parentName: string, out: ControlInfo[]): void {
    if (!Array.isArray(children)) return;
    for (const item of children) {
        if (!isMap(item)) continue;
        for (const name of Object.keys(item)) {
            const body = item[name];
            const def: YamlMap = isMap(body) ? body : {};
            const attributes: [string, string][] = [];
            for (const k of Object.keys(def)) {
                if (["Control", "Variant", "Group", "Properties", "Children"].indexOf(k) < 0) {
                    attributes.push([k, asString(def[k])]);
                }
            }
            const path = `${parentPath} > ${name}`;
            out.push({
                no: out.length + 1,
                name,
                controlType: asString(def["Control"]),
                variant: asString(def["Variant"]),
                group: asString(def["Group"]),
                depth,
                path,
                parentName,
                properties: asPairs(def["Properties"]),
                attributes,
            });
            extractControls(def["Children"], depth + 1, path, name, out);
        }
    }
}

function buildScreens(doc: YamlMap): ScreenInfo[] {
    const result: ScreenInfo[] = [];
    const screens = isMap(doc["Screens"]) ? (doc["Screens"] as YamlMap) : {};
    const editor = isMap(doc["EditorState"]) ? (doc["EditorState"] as YamlMap) : {};

    // 画面の並び順（EditorState.ScreensOrder があれば優先）
    const order: string[] = [];
    const so = editor["ScreensOrder"];
    if (Array.isArray(so)) {
        for (const s of so) {
            const n = asString(s);
            if (n in screens && order.indexOf(n) < 0) order.push(n);
        }
    }
    for (const n of Object.keys(screens)) {
        if (order.indexOf(n) < 0) order.push(n);
    }

    for (const name of order) {
        const def = isMap(screens[name]) ? (screens[name] as YamlMap) : {};
        const controls: ControlInfo[] = [];
        extractControls(def["Children"], 0, name, name, controls);
        result.push({ name, kind: "screen", sheetName: "", properties: asPairs(def["Properties"]), customProperties: [], controls });
    }

    const comps = isMap(doc["ComponentDefinitions"]) ? (doc["ComponentDefinitions"] as YamlMap) : {};
    for (const name of Object.keys(comps)) {
        const def = isMap(comps[name]) ? (comps[name] as YamlMap) : {};
        const controls: ControlInfo[] = [];
        extractControls(def["Children"], 0, name, name, controls);
        const props = asPairs(def["Properties"]);
        for (const k of Object.keys(def)) {
            if (["Properties", "Children", "CustomProperties"].indexOf(k) < 0) props.unshift([`[属性] ${k}`, asString(def[k])]);
        }
        const customProps: [string, string][] = [];
        const cp = def["CustomProperties"];
        if (isMap(cp)) {
            for (const k of Object.keys(cp)) {
                const v = cp[k];
                if (isMap(v)) {
                    const desc = Object.keys(v).map((p) => `${p}: ${asString(v[p])}`).join("\n");
                    customProps.push([k, desc]);
                } else {
                    customProps.push([k, asString(v)]);
                }
            }
        }
        result.push({ name, kind: "component", sheetName: "", properties: props, customProperties: customProps, controls });
    }
    return result;
}

// ---------------------------------------------------------------------------
// 数式の解析（変数・コレクション・画面遷移・フロー等）
// ---------------------------------------------------------------------------
const IDENT = "(?:'(?:[^']|'')+'|[A-Za-z_\\u00C0-\\uFFFF][A-Za-z0-9_\\u00C0-\\uFFFF]*)";

/** 文字列リテラルとコメントを除去 */
function stripLiterals(formula: string): string {
    return formula
        .replace(/"(?:[^"]|"")*"/g, '""')
        .replace(/\/\/[^\n]*/g, "")
        .replace(/\/\*[\s\S]*?\*\//g, "");
}

function normIdent(s: string): string {
    const t = s.trim();
    return t.startsWith("'") && t.endsWith("'") ? t.substring(1, t.length - 1).replace(/''/g, "'") : t;
}

/** 関数呼び出し fn( の直後の第1引数（識別子）を取り出す */
function firstArgs(code: string, fnNames: string[]): string[] {
    const re = new RegExp(`(?:^|[^A-Za-z0-9_.\\u00C0-\\uFFFF])(?:${fnNames.join("|")})\\s*\\(\\s*(${IDENT})`, "gi");
    const out: string[] = [];
    let m: RegExpExecArray | null;
    while ((m = re.exec(code)) !== null) out.push(normIdent(m[1]));
    return out;
}

/** UpdateContext({a: 1, b: 2}) / Navigate(x, y, {a: 1}) のレコード内キーを取り出す */
function contextVars(code: string): string[] {
    const out: string[] = [];
    const re = /(?:UpdateContext\s*\(\s*\{|Navigate\s*\([^{}]*?\{)/gi;
    let m: RegExpExecArray | null;
    while ((m = re.exec(code)) !== null) {
        // 対応する } までを取得（ネストに対応）
        let depth = 1;
        let i = re.lastIndex;
        const start = i;
        while (i < code.length && depth > 0) {
            if (code[i] === "{") depth++;
            else if (code[i] === "}") depth--;
            i++;
        }
        const body = code.substring(start, i - 1);
        // トップレベル（ネスト0）のキーのみ
        let d = 0;
        let seg = "";
        const segments: string[] = [];
        for (const ch of body) {
            if (ch === "{" || ch === "(" || ch === "[") d++;
            if (ch === "}" || ch === ")" || ch === "]") d--;
            if (ch === "," && d === 0) { segments.push(seg); seg = ""; continue; }
            seg += ch;
        }
        segments.push(seg);
        for (const s of segments) {
            const km = new RegExp(`^\\s*(${IDENT})\\s*:`).exec(s);
            if (km) out.push(normIdent(km[1]));
        }
    }
    return out;
}

interface RefRow {
    name: string;
    kind: string;
    op: string;
    loc: FormulaLocation;
}

function analyzeReferences(formulas: FormulaLocation[], screenNames: string[], controlNames: Set<string>): RefRow[] {
    const defs: RefRow[] = [];
    const globals = new Set<string>();
    const contexts = new Set<string>();
    const collections = new Set<string>();
    const flows = new Set<string>();
    const dataSources = new Set<string>();

    for (const f of formulas) {
        const code = stripLiterals(f.formula);
        for (const n of firstArgs(code, ["Set"])) { globals.add(n); defs.push({ name: n, kind: "グローバル変数", op: "設定 (Set)", loc: f }); }
        for (const n of contextVars(code)) { contexts.add(n); defs.push({ name: n, kind: "コンテキスト変数", op: "設定 (UpdateContext/Navigate)", loc: f }); }
        for (const n of firstArgs(code, ["ClearCollect", "Collect"])) { collections.add(n); defs.push({ name: n, kind: "コレクション", op: "設定 (Collect/ClearCollect)", loc: f }); }
        for (const n of firstArgs(code, ["Clear"])) { collections.add(n); defs.push({ name: n, kind: "コレクション", op: "クリア (Clear)", loc: f }); }
        for (const n of firstArgs(code, ["Navigate"])) {
            defs.push({ name: n, kind: "画面遷移", op: "遷移先 (Navigate)", loc: f });
        }
        const flowRe = new RegExp(`(${IDENT})\\s*\\.\\s*Run\\s*\\(`, "g");
        let m: RegExpExecArray | null;
        while ((m = flowRe.exec(code)) !== null) {
            const n = normIdent(m[1]);
            flows.add(n);
            defs.push({ name: n, kind: "フロー (Power Automate)", op: "呼び出し (.Run)", loc: f });
        }
        for (const n of firstArgs(code, ["Patch", "Remove", "RemoveIf", "UpdateIf", "SubmitForm"])) {
            dataSources.add(n);
            defs.push({ name: n, kind: "データソース(推定)", op: "更新", loc: f });
        }
        for (const n of firstArgs(code, ["Refresh"])) {
            dataSources.add(n);
            defs.push({ name: n, kind: "データソース(推定)", op: "再読込 (Refresh)", loc: f });
        }
        for (const n of firstArgs(code, ["Filter", "LookUp", "Search", "Sort", "SortByColumns", "CountRows", "First", "Last", "Distinct", "AddColumns", "ShowColumns"])) {
            dataSources.add(n);
        }
        if (f.property === "Items" || f.property === "DataSource") {
            const im = new RegExp(`^=\\s*(${IDENT})\\s*$`).exec(code.trim());
            if (im) dataSources.add(normIdent(im[1]));
        }
    }

    // 変数・コレクション・コントロール・画面として既知のものはデータソース候補から除外
    for (const n of Array.from(dataSources)) {
        if (globals.has(n) || contexts.has(n) || collections.has(n) || controlNames.has(n) || screenNames.indexOf(n) >= 0
            || ["ThisItem", "Self", "Parent", "ThisRecord", "App", "Host", "true", "false", "Blank"].indexOf(n) >= 0) {
            dataSources.delete(n);
        }
    }

    // 参照箇所の抽出（設定箇所以外で名前が出現する箇所）
    const refs: RefRow[] = [];
    const targets: [string, string][] = [];
    globals.forEach((n) => targets.push([n, "グローバル変数"]));
    contexts.forEach((n) => { if (!globals.has(n)) targets.push([n, "コンテキスト変数"]); });
    collections.forEach((n) => targets.push([n, "コレクション"]));
    dataSources.forEach((n) => targets.push([n, "データソース(推定)"]));
    flows.forEach((n) => { if (!dataSources.has(n)) targets.push([n, "フロー (Power Automate)"]); });

    const defKey = new Set<string>(defs.map((d) => `${d.name}|${d.loc.screen}|${d.loc.control}|${d.loc.property}`));
    for (const [name, kind] of targets) {
        const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
        const pattern = /^[A-Za-z0-9_À-￿]+$/.test(name)
            ? new RegExp(`(?:^|[^A-Za-z0-9_.\\u00C0-\\uFFFF'])${escaped}(?![A-Za-z0-9_\\u00C0-\\uFFFF])`)
            : new RegExp(`'${escaped.replace(/'/g, "''")}'`);
        for (const f of formulas) {
            if (!pattern.test(stripLiterals(f.formula))) continue;
            if (defKey.has(`${name}|${f.screen}|${f.control}|${f.property}`)) continue;
            refs.push({ name, kind, op: "参照", loc: f });
        }
    }

    const kindOrder = ["グローバル変数", "コンテキスト変数", "コレクション", "データソース(推定)", "フロー (Power Automate)", "画面遷移"];
    const all = defs.concat(refs);
    all.sort((a, b) => {
        const ka = kindOrder.indexOf(a.kind) - kindOrder.indexOf(b.kind);
        if (ka !== 0) return ka;
        if (a.name !== b.name) return a.name < b.name ? -1 : 1;
        if (a.op !== b.op) return a.op === "参照" ? 1 : -1;
        return 0;
    });
    return all;
}

// ---------------------------------------------------------------------------
// 出力ユーティリティ
// ---------------------------------------------------------------------------
function cell(v: string | number): CellValue {
    if (typeof v === "number") return v;
    let s = v;
    if (s.length > MAX_CELL) s = s.substring(0, MAX_CELL) + "\n…（文字数上限のため省略）";
    // "=" 等で始まる文字列は数式として解釈されないよう先頭に ' を付ける
    if (/^[=+\-@]/.test(s)) s = "'" + s;
    return s;
}

function categorize(prop: string): string {
    if (prop.startsWith("[属性]")) return "属性";
    if (prop.startsWith("（")) return "";
    if (/^On[A-Z]/.test(prop)) return "イベント";
    if (/^(X|Y|Width|Height|ZIndex|Padding.*|.*Align.*|Template(Size|Padding|Width|Height)|AutoHeight|Wrap.*|Layout.*|Direction|Gap|Radius.*|Size)$/.test(prop)) return "レイアウト";
    if (/(Color|Fill|Font|FontWeight|Italic|Underline|Strikethrough|Border.*|Image.*|Theme|Shadow.*|Transparency|Style)$/.test(prop) || /^(Font|Border|Hover|Pressed|Disabled|Focused)/.test(prop)) return "書式";
    return "データ・動作";
}

function sanitizeSheetName(base: string, used: Set<string>): string {
    let name = base.replace(/[\[\]:*?\/\\]/g, "_").replace(/^'+|'+$/g, "");
    if (name.length > 31) name = name.substring(0, 31);
    let candidate = name;
    let i = 2;
    while (used.has(candidate.toLowerCase())) {
        const suffix = `(${i})`;
        candidate = name.substring(0, 31 - suffix.length) + suffix;
        i++;
    }
    used.add(candidate.toLowerCase());
    return candidate;
}

function writeRows(sheet: ExcelScript.Worksheet, startRow: number, rows: CellValue[][]): void {
    if (rows.length === 0) return;
    const width = rows[0].length;
    for (let i = 0; i < rows.length; i += WRITE_CHUNK) {
        const chunk = rows.slice(i, i + WRITE_CHUNK);
        sheet.getRangeByIndexes(startRow + i, 0, chunk.length, width).setValues(chunk);
    }
}

function styleHeader(range: ExcelScript.Range, color: string = COLOR_HEADER): void {
    range.getFormat().getFill().setColor(color);
    range.getFormat().getFont().setColor("#FFFFFF");
    range.getFormat().getFont().setBold(true);
}

function styleTitle(range: ExcelScript.Range): void {
    range.getFormat().getFont().setBold(true);
    range.getFormat().getFont().setSize(14);
}

function styleSection(range: ExcelScript.Range): void {
    range.getFormat().getFill().setColor(COLOR_SECTION);
    range.getFormat().getFont().setBold(true);
}

function setWidths(sheet: ExcelScript.Worksheet, widths: number[]): void {
    for (let i = 0; i < widths.length; i++) {
        sheet.getRangeByIndexes(0, i, 1, 1).getEntireColumn().getFormat().setColumnWidth(widths[i]);
    }
}

function finishTable(sheet: ExcelScript.Worksheet, headerRow: number, rowCount: number, colCount: number): void {
    const range = sheet.getRangeByIndexes(headerRow, 0, rowCount + 1, colCount);
    range.getFormat().setWrapText(true);
    range.getFormat().setVerticalAlignment(ExcelScript.VerticalAlignment.top);
    const borders = range.getFormat().getRangeBorder(ExcelScript.BorderIndex.insideHorizontal);
    borders.setStyle(ExcelScript.BorderLineStyle.continuous);
    borders.setColor("#D9D9D9");
}

/** 連続する同色の行をまとめて塗りつぶす */
function fillRows(sheet: ExcelScript.Worksheet, startRow: number, colors: string[], colCount: number): void {
    let i = 0;
    while (i < colors.length) {
        const c = colors[i];
        let j = i + 1;
        while (j < colors.length && colors[j] === c) j++;
        if (c) sheet.getRangeByIndexes(startRow + i, 0, j - i, colCount).getFormat().getFill().setColor(c);
        i = j;
    }
}

function linkTo(range: ExcelScript.Range, sheetName: string, text: string): void {
    range.setHyperlink({ documentReference: `'${sheetName.replace(/'/g, "''")}'!A1`, textToDisplay: text, screenTip: `${sheetName} シートへ移動` });
}

// ---------------------------------------------------------------------------
// シート出力
// ---------------------------------------------------------------------------
function writeScreenSheet(workbook: ExcelScript.Workbook, screen: ScreenInfo): void {
    const sheet = workbook.addWorksheet(screen.sheetName);
    const COLS = 8;
    const kindLabel = screen.kind === "screen" ? "画面" : "コンポーネント";
    // 折り返し設定・見出し固定より前に列幅を確定させる。
    // デフォルト幅のままだと C 列（画面プロパティの値）の長い値が大きく折り返されて行が高くなり、
    // 固定範囲が表示領域を超えて freezeRows が失敗するため。
    setWidths(sheet, [40, 160, 130, 150, 110, 140, 75, 420]);

    sheet.getRange("A1").setValue(`${kindLabel}: ${screen.name}`);
    styleTitle(sheet.getRange("A1"));
    linkTo(sheet.getRange("E1"), SHEET_OVERVIEW, "← アプリ概要へ戻る");

    // --- 画面プロパティ ---
    let r = 2;
    sheet.getRangeByIndexes(r, 0, 1, COLS).getFormat().getFill().setColor(COLOR_SECTION);
    sheet.getRangeByIndexes(r, 0, 1, 1).setValue(`■ ${kindLabel}のプロパティ`);
    styleSection(sheet.getRangeByIndexes(r, 0, 1, COLS));
    r++;
    const screenProps: CellValue[][] = [];
    for (const [k, v] of screen.properties) screenProps.push([cell(k), cell(categorize(k)), cell(v)]);
    for (const [k, v] of screen.customProperties) screenProps.push([cell(k), "カスタムプロパティ", cell(v)]);
    if (screenProps.length === 0) screenProps.push(["（設定なし）", "", ""]);
    const spHeader = sheet.getRangeByIndexes(r, 0, 1, 3);
    spHeader.setValues([["プロパティ", "区分", "値・数式"]]);
    styleHeader(spHeader);
    writeRows(sheet, r + 1, screenProps);
    // 値列は H 列まで結合せず、C列に書いて折り返し
    finishTable(sheet, r, screenProps.length, 3);
    r += screenProps.length + 2;

    // --- コントロール詳細 ---
    sheet.getRangeByIndexes(r, 0, 1, 1).setValue(`■ コントロールとプロパティ（${screen.controls.length} 個）`);
    styleSection(sheet.getRangeByIndexes(r, 0, 1, COLS));
    r++;
    const headerRow = r;
    const header = ["No", "階層", "コントロール名", "種類", "親", "プロパティ", "区分", "値・数式"];
    sheet.getRangeByIndexes(headerRow, 0, 1, COLS).setValues([header]);
    styleHeader(sheet.getRangeByIndexes(headerRow, 0, 1, COLS));

    const rows: CellValue[][] = [];
    const colors: string[] = [];
    const eventRows: number[] = [];
    for (const c of screen.controls) {
        const tree = (c.depth > 0 ? "　".repeat(c.depth) + "└ " : "") + c.name;
        let typeLabel = c.controlType || "(不明)";
        if (c.variant) typeLabel += `\n[${c.variant}]`;
        if (c.group) typeLabel += `\nグループ: ${c.group}`;
        const props: [string, string][] = c.attributes.map((a): [string, string] => [`[属性] ${a[0]}`, a[1]]).concat(c.properties);
        if (props.length === 0) props.push(["（既定値のみ）", ""]);
        props.forEach(([k, v], idx) => {
            rows.push([idx === 0 ? c.no : "", idx === 0 ? cell(tree) : "", cell(c.name), cell(typeLabel), cell(c.parentName), cell(k), cell(categorize(k)), cell(v)]);
            colors.push(idx === 0 ? COLOR_CONTROL_ROW : "");
            if (/^On[A-Z]/.test(k)) eventRows.push(rows.length - 1);
        });
    }
    if (rows.length > 0) {
        writeRows(sheet, headerRow + 1, rows);
        fillRows(sheet, headerRow + 1, colors, COLS);
        for (const er of eventRows) {
            sheet.getRangeByIndexes(headerRow + 1 + er, 5, 1, 3).getFormat().getFill().setColor(COLOR_EVENT);
        }
        finishTable(sheet, headerRow, rows.length, COLS);
        sheet.getAutoFilter().apply(sheet.getRangeByIndexes(headerRow, 0, rows.length + 1, COLS));
    }
    try {
        sheet.getFreezePanes().freezeRows(headerRow + 1);
    } catch (e) {
        console.log(`警告: '${screen.sheetName}' シートの見出し固定に失敗したため、固定せずに続行します（${e}）。`);
    }
}

function writeOverview(workbook: ExcelScript.Workbook, doc: YamlMap, screens: ScreenInfo[], events: FormulaLocation[]): ExcelScript.Worksheet {
    const sheet = workbook.addWorksheet(SHEET_OVERVIEW);
    const COLS = 6;
    sheet.getRange("A1").setValue("Power Apps アプリ設計書");
    styleTitle(sheet.getRange("A1"));
    sheet.getRange("A2").setValue(`出力日時: ${new Date().toLocaleString("ja-JP")}`);

    let r = 3;
    // --- シート一覧 ---
    sheet.getRangeByIndexes(r, 0, 1, 1).setValue("■ 画面・コンポーネント一覧");
    styleSection(sheet.getRangeByIndexes(r, 0, 1, COLS));
    r++;
    const h1 = sheet.getRangeByIndexes(r, 0, 1, COLS);
    h1.setValues([["No", "種別", "名前", "シート", "コントロール数", "イベント数"]]);
    styleHeader(h1);
    r++;
    const listStart = r;
    const listRows: CellValue[][] = screens.map((s, i) => {
        const evCount = events.filter((e) => e.screen === s.name).length;
        return [i + 1, s.kind === "screen" ? "画面" : "コンポーネント", cell(s.name), cell(s.sheetName), s.controls.length, evCount];
    });
    for (const nav of [SHEET_CONTROLS, SHEET_EVENTS, SHEET_REFS]) listRows.push(["", "一覧", cell(nav), cell(nav), "", ""]);
    writeRows(sheet, listStart, listRows);
    listRows.forEach((row, i) => {
        linkTo(sheet.getRangeByIndexes(listStart + i, 3, 1, 1), String(row[3]).replace(/^'/, ""), String(row[3]).replace(/^'/, ""));
    });
    finishTable(sheet, listStart - 1, listRows.length, COLS);
    r = listStart + listRows.length + 1;

    // --- App プロパティ ---
    sheet.getRangeByIndexes(r, 0, 1, 1).setValue("■ App のプロパティ（OnStart / Formulas など）");
    styleSection(sheet.getRangeByIndexes(r, 0, 1, COLS));
    r++;
    const h2 = sheet.getRangeByIndexes(r, 0, 1, 3);
    h2.setValues([["プロパティ", "区分", "値・数式"]]);
    styleHeader(h2);
    r++;
    const app = isMap(doc["App"]) ? (doc["App"] as YamlMap) : {};
    const appRows: CellValue[][] = asPairs(app["Properties"]).map(([k, v]) => [cell(k), cell(categorize(k)), cell(v)]);
    for (const k of Object.keys(app)) {
        if (k !== "Properties") appRows.push([cell(`[属性] ${k}`), "属性", cell(asString(app[k]))]);
    }
    if (appRows.length === 0) appRows.push(["（App.pa.yaml が未入力、または設定なし）", "", ""]);
    writeRows(sheet, r, appRows);
    finishTable(sheet, r - 1, appRows.length, 3);
    r += appRows.length + 1;

    // --- その他トップレベル要素（DataSources など、YAML に含まれていれば） ---
    const known = ["App", "Screens", "ComponentDefinitions", "EditorState"];
    const others = Object.keys(doc).filter((k) => known.indexOf(k) < 0);
    if (others.length > 0) {
        sheet.getRangeByIndexes(r, 0, 1, 1).setValue("■ その他の定義");
        styleSection(sheet.getRangeByIndexes(r, 0, 1, COLS));
        r++;
        const h3 = sheet.getRangeByIndexes(r, 0, 1, 3);
        h3.setValues([["要素", "名前", "内容"]]);
        styleHeader(h3);
        r++;
        const oRows: CellValue[][] = [];
        for (const k of others) {
            const v = doc[k];
            if (isMap(v)) {
                for (const n of Object.keys(v)) oRows.push([cell(k), cell(n), cell(asString(v[n]))]);
            } else {
                oRows.push([cell(k), "", cell(asString(v))]);
            }
        }
        writeRows(sheet, r, oRows);
        finishTable(sheet, r - 1, oRows.length, 3);
    }
    setWidths(sheet, [130, 110, 200, 160, 90, 80]);
    sheet.getRange("C:C").getFormat().setColumnWidth(420);
    return sheet;
}

function writeControlList(workbook: ExcelScript.Workbook, screens: ScreenInfo[]): void {
    const sheet = workbook.addWorksheet(SHEET_CONTROLS);
    const header = ["画面", "No", "階層", "コントロール名", "種類", "グループ", "X", "Y", "Width", "Height", "Visible", "主な値（Text / Items / Default）", "設定イベント"];
    const COLS = header.length;
    sheet.getRangeByIndexes(0, 0, 1, COLS).setValues([header]);
    styleHeader(sheet.getRangeByIndexes(0, 0, 1, COLS));

    const rows: CellValue[][] = [];
    const colors: string[] = [];
    for (const s of screens) {
        for (const c of s.controls) {
            const p: Record<string, string> = {};
            for (const [k, v] of c.properties) p[k] = v;
            const main: string[] = [];
            for (const k of ["Text", "Items", "Default", "Image", "Icon", "DataSource", "Item"]) {
                if (p[k] !== undefined) main.push(`${k}: ${p[k]}`);
            }
            const evs = c.properties.filter(([k]) => /^On[A-Z]/.test(k)).map(([k]) => k).join(", ");
            const tree = (c.depth > 0 ? "　".repeat(c.depth) + "└ " : "") + c.name;
            rows.push([cell(s.name), c.no, cell(tree), cell(c.name), cell(c.controlType + (c.variant ? `\n[${c.variant}]` : "")), cell(c.group),
                cell(p["X"] || ""), cell(p["Y"] || ""), cell(p["Width"] || ""), cell(p["Height"] || ""), cell(p["Visible"] || ""), cell(main.join("\n")), cell(evs)]);
            colors.push(COLOR_DEPTH[Math.min(c.depth, COLOR_DEPTH.length - 1)]);
        }
    }
    if (rows.length > 0) {
        writeRows(sheet, 1, rows);
        fillRows(sheet, 1, colors.map((c) => (c === "#FFFFFF" ? "" : c)), COLS);
        finishTable(sheet, 0, rows.length, COLS);
        sheet.getAutoFilter().apply(sheet.getRangeByIndexes(0, 0, rows.length + 1, COLS));
    }
    sheet.getFreezePanes().freezeRows(1);
    setWidths(sheet, [100, 40, 160, 130, 150, 80, 70, 70, 70, 70, 80, 320, 120]);
}

function writeEvents(workbook: ExcelScript.Workbook, events: FormulaLocation[]): void {
    const sheet = workbook.addWorksheet(SHEET_EVENTS);
    const header = ["No", "画面", "コントロール", "イベント", "数式"];
    sheet.getRangeByIndexes(0, 0, 1, header.length).setValues([header]);
    styleHeader(sheet.getRangeByIndexes(0, 0, 1, header.length));
    const rows: CellValue[][] = events.map((e, i) => [i + 1, cell(e.screen), cell(e.control), cell(e.property), cell(e.formula)]);
    if (rows.length > 0) {
        writeRows(sheet, 1, rows);
        finishTable(sheet, 0, rows.length, header.length);
        sheet.getAutoFilter().apply(sheet.getRangeByIndexes(0, 0, rows.length + 1, header.length));
    }
    sheet.getFreezePanes().freezeRows(1);
    setWidths(sheet, [40, 110, 140, 110, 520]);
}

function writeReferences(workbook: ExcelScript.Workbook, refs: RefRow[]): void {
    const sheet = workbook.addWorksheet(SHEET_REFS);
    const header = ["名前", "種別", "操作", "画面", "コントロール", "プロパティ", "数式"];
    sheet.getRangeByIndexes(0, 0, 1, header.length).setValues([header]);
    styleHeader(sheet.getRangeByIndexes(0, 0, 1, header.length));
    const rows: CellValue[][] = refs.map((x) => [cell(x.name), cell(x.kind), cell(x.op), cell(x.loc.screen), cell(x.loc.control), cell(x.loc.property), cell(x.loc.formula)]);
    if (rows.length > 0) {
        writeRows(sheet, 1, rows);
        fillRows(sheet, 1, refs.map((x) => (x.op === "参照" ? "" : COLOR_EVENT)), header.length);
        finishTable(sheet, 0, rows.length, header.length);
        sheet.getAutoFilter().apply(sheet.getRangeByIndexes(0, 0, rows.length + 1, header.length));
    }
    sheet.getFreezePanes().freezeRows(1);
    setWidths(sheet, [130, 120, 170, 100, 130, 100, 420]);
}

// ---------------------------------------------------------------------------
// 入力読み込み
// ---------------------------------------------------------------------------
function readInput(sheet: ExcelScript.Worksheet): string {
    const used = sheet.getUsedRange(true);
    if (!used) return "";
    const values = used.getValues();
    const lines: string[] = [];
    for (const row of values) {
        // 1行に複数列ある場合（タブ文字で列分割されて貼り付けられた場合）はタブで連結し直す
        const cells = row.map((v) => (v === null || v === undefined ? "" : String(v)));
        while (cells.length > 0 && cells[cells.length - 1] === "") cells.pop();
        lines.push(cells.join("\t"));
    }
    return lines.join("\n");
}

function ensureInputSheet(workbook: ExcelScript.Workbook): ExcelScript.Worksheet | undefined {
    const sheet = workbook.getWorksheet(INPUT_SHEET);
    if (sheet) return sheet;
    const created = workbook.addWorksheet(INPUT_SHEET);
    created.getRange("A1").setValue("ここ（A列）に .msapp 内の Src フォルダにある *.pa.yaml の内容を貼り付けて、再度スクリプトを実行してください。この行は削除してください。");
    created.getRange("A:A").getFormat().setColumnWidth(600);
    created.activate();
    return undefined;
}

// ---------------------------------------------------------------------------
// メイン
// ---------------------------------------------------------------------------
function main(workbook: ExcelScript.Workbook) {
    const inputSheet = ensureInputSheet(workbook);
    if (!inputSheet) {
        console.log(`'${INPUT_SHEET}' シートを作成しました。A列に *.pa.yaml の内容を貼り付けてから再実行してください。`);
        return;
    }

    const text = readInput(inputSheet);
    if (!text.trim()) {
        console.log(`エラー: '${INPUT_SHEET}' シートが空です。`);
        return;
    }

    const doc = new YamlParser(text).parse();
    const screens = buildScreens(doc);
    if (screens.length === 0 && !isMap(doc["App"])) {
        console.log("エラー: 画面定義（Screens:）が見つかりません。*.pa.yaml の内容が貼り付けられているか、インデント（先頭の空白）が保たれているか確認してください。");
        return;
    }

    // 既存の出力シートを削除
    for (const ws of workbook.getWorksheets()) {
        const n = ws.getName();
        if ([SHEET_OVERVIEW, SHEET_CONTROLS, SHEET_EVENTS, SHEET_REFS].indexOf(n) >= 0 || n.startsWith(SCREEN_PREFIX) || n.startsWith(COMPONENT_PREFIX)) {
            ws.delete();
        }
    }

    // シート名の割り当て
    const usedNames = new Set<string>(workbook.getWorksheets().map((w) => w.getName().toLowerCase()));
    [SHEET_OVERVIEW, SHEET_CONTROLS, SHEET_EVENTS, SHEET_REFS].forEach((n) => usedNames.add(n.toLowerCase()));
    for (const s of screens) {
        s.sheetName = sanitizeSheetName((s.kind === "screen" ? SCREEN_PREFIX : COMPONENT_PREFIX) + s.name, usedNames);
    }

    // 全数式の収集
    const formulas: FormulaLocation[] = [];
    const app = isMap(doc["App"]) ? (doc["App"] as YamlMap) : {};
    for (const [k, v] of asPairs(app["Properties"])) formulas.push({ screen: "App", control: "App", property: k, formula: v });
    const controlNames = new Set<string>();
    for (const s of screens) {
        for (const [k, v] of s.properties) formulas.push({ screen: s.name, control: s.name, property: k, formula: v });
        for (const c of s.controls) {
            controlNames.add(c.name);
            for (const [k, v] of c.properties) formulas.push({ screen: s.name, control: c.name, property: k, formula: v });
        }
    }
    const events = formulas.filter((f) => /^On[A-Z]/.test(f.property) || (f.screen === "App" && f.property === "Formulas"));
    const refs = analyzeReferences(formulas, screens.filter((s) => s.kind === "screen").map((s) => s.name), controlNames);

    // 出力
    const overview = writeOverview(workbook, doc, screens, events);
    writeControlList(workbook, screens);
    writeEvents(workbook, events);
    writeReferences(workbook, refs);
    for (const s of screens) writeScreenSheet(workbook, s);

    // シートの並び順: 概要 → 一覧 → 各画面
    overview.setPosition(0);
    let pos = 1;
    for (const n of [SHEET_CONTROLS, SHEET_EVENTS, SHEET_REFS]) {
        const ws = workbook.getWorksheet(n);
        if (ws) ws.setPosition(pos++);
    }
    for (const s of screens) {
        const ws = workbook.getWorksheet(s.sheetName);
        if (ws) ws.setPosition(pos++);
    }
    overview.activate();

    const ctrlTotal = screens.reduce((a, s) => a + s.controls.length, 0);
    console.log(`設計書を出力しました（画面・コンポーネント: ${screens.length}、コントロール: ${ctrlTotal}、イベント: ${events.length}）。`);
}
