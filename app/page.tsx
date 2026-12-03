"use client";

import { ChangeEvent, useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";
import { FREQUENT_GIVEN_NAMES, FREQUENT_SURNAMES, NAME_DICTIONARY_INFO } from "./frequent-name-dictionary";

type RuleCategory =
  | "利用者名"
  | "職員名"
  | "施設・組織名"
  | "連絡先"
  | "住所"
  | "識別子"
  | "氏名候補";

type AuditItem = {
  sheet: string;
  cell: string;
  category: RuleCategory;
  before: string;
  after: string;
  reason: string;
};

type Confidence = "高" | "中";

type RemovalItem = {
  sheet: string;
  cell: string;
  category: RuleCategory;
  detected: string;
  replacement: string;
  reason: string;
  confidence: Confidence;
  count: number;
};

type ToggleKey = "contacts" | "addresses" | "headers" | "roleNames";

const COMMON_SURNAMES = [
  "佐藤", "鈴木", "高橋", "田中", "伊藤", "渡辺", "山本", "中村", "小林", "加藤",
  "吉田", "山田", "佐々木", "山口", "松本", "井上", "木村", "林", "斎藤", "清水",
  "山崎", "森", "池田", "橋本", "阿部", "石川", "山下", "中島", "石井", "小川",
  "前田", "岡田", "長谷川", "藤田", "後藤", "近藤", "村上", "遠藤", "青木", "坂本",
  "斉藤", "福田", "太田", "西村", "藤井", "金子", "岡本", "藤原", "三浦", "中野",
  "中川", "原田", "松田", "竹内", "小野", "田村", "中山", "和田", "石田", "森田",
  "上田", "原", "内田", "柴田", "酒井", "宮崎", "横山", "高木", "安藤", "宮本",
  "大野", "小島", "谷口", "今井", "工藤", "高田", "増田", "丸山", "杉山", "村田",
  "大塚", "新井", "小山", "平野", "藤本", "河野", "上野", "武田", "野口", "松井",
  "千葉", "岩崎", "菅原", "木下", "久保", "佐野", "野村", "松尾", "市川", "菊地",
  "杉本", "古川", "島田", "水野", "桜井", "吉川", "川口", "五十嵐", "平田", "本田",
];

const HEADER_RULES: Array<{ pattern: RegExp; category: RuleCategory; label: string }> = [
  { pattern: /^(利用者|入居者|対象者|患者)(氏名|名|名前)?$/u, category: "利用者名", label: "利用者" },
  { pattern: /^(職員名|職員氏名|記入者|記録者|担当者|作成者|日直|夜間オンコール|早番総括|遅番総括)$/u, category: "職員名", label: "職員" },
  { pattern: /^(施設名|事業所名|法人名|病院名|医療機関名)$/u, category: "施設・組織名", label: "施設" },
  { pattern: /^(住所|所在地|居住地)$/u, category: "住所", label: "住所" },
  { pattern: /^(電話|電話番号|携帯|携帯番号|連絡先|メール|メールアドレス|e-?mail)$/iu, category: "連絡先", label: "連絡先" },
  { pattern: /^(被保険者番号|介護保険番号|個人番号|マイナンバー)$/u, category: "識別子", label: "識別子" },
];

const FALSE_NAME_WORDS = new Set([
  "同様", "様子", "娘", "息子", "お母", "お父", "お母さん", "お父さん", "お母様", "お父様", "ご家族", "ご本人", "奥", "旦那", "お婆", "お爺",
  "本人", "利用者", "入居者", "対象者", "患者", "家族", "長女", "長男", "次女", "次男",
  "夫", "妻", "父", "母", "兄", "姉", "弟", "妹", "内科", "外科", "営繕", "病院", "市立",
  "施設", "法人", "生活", "担当", "夜勤", "早番", "遅番", "看護", "介護", "相談", "医師",
  "支援", "記録", "食事", "入浴", "排泄", "服薬", "巡回", "受診", "体温", "血圧", "居室",
  "午前", "午後", "状態", "良好", "確認", "対応", "訪問", "連絡", "予定", "変更", "経過",
]);

const NAME_ROLE_SUFFIXES = [
  "ケアマネジャー", "ケアマネージャー", "サービス管理責任者", "施設長", "副主任", "主任", "相談員",
  "看護師", "准看護師", "介護士", "介護職", "医師", "先生", "ケアマネ", "CW", "SW", "ＣＷ", "ＳＷ",
  "様", "さん", "氏", "君",
].sort((a, b) => b.length - a.length);

const NAME_CONTEXT_LABELS = [
  "夜間オンコール", "早番総括", "遅番総括", "記入者", "記録者", "担当者", "作成者", "利用者",
  "入居者", "対象者", "患者", "職員", "日直", "氏名", "名前",
].sort((a, b) => b.length - a.length);

const JAPANESE_NAME_TOKEN = "[一-龯々﨑髙邊邉濵濱渡邊渡邉ぁ-んァ-ヶー]";
const KANJI_NAME_TOKEN = "[一-龯々﨑髙邊邉濵濱渡邊渡邉]";
const FREQUENT_SURNAME_SET = new Set<string>(FREQUENT_SURNAMES);
// IPADIC's conservative noun exclusion also removes these conventional names.
// Keep a small explicit supplement; a surname match is still required.
const FREQUENT_GIVEN_NAME_SET = new Set<string>([...FREQUENT_GIVEN_NAMES, "太郎", "花子"]);

const normalizeNameCandidate = (value: string) => value.trim().replace(/[ 　]+/gu, " ");

const isPlausibleName = (value: string) => {
  const normalized = normalizeNameCandidate(value);
  const compact = normalized.replace(/[ 　]/gu, "");
  const parts = normalized.split(" ");
  if (compact.length < 2 || compact.length > 10) return false;
  if (FALSE_NAME_WORDS.has(compact)) return false;
  if (parts.some((part) => FALSE_NAME_WORDS.has(part))) return false;
  if (Array.from(FALSE_NAME_WORDS).some((word) => compact === `ご${word}` || compact === `${word}本人`)) return false;
  return new RegExp(`^${JAPANESE_NAME_TOKEN}{2,10}$`, "u").test(compact);
};

const isDictionaryFullName = (value: string) => {
  const compact = normalizeNameCandidate(value).replace(/[ 　]/gu, "");
  for (let split = 2; split <= Math.min(4, compact.length - 1); split += 1) {
    if (FREQUENT_SURNAME_SET.has(compact.slice(0, split)) && FREQUENT_GIVEN_NAME_SET.has(compact.slice(split))) {
      return true;
    }
  }
  return false;
};

// A shape-only match is insufficient evidence: care descriptions also contain
// Japanese words separated by spaces or ending in 様/さん.
const hasNameEvidence = (value: string, allowSurname = false) => {
  if (!isPlausibleName(value)) return false;
  const normalized = normalizeNameCandidate(value);
  const compact = normalized.replace(/[ 　]/gu, "");
  if (allowSurname && FREQUENT_SURNAME_SET.has(compact)) return true;
  const parts = normalized.split(" ");
  if (parts.length === 2) {
    return FREQUENT_SURNAME_SET.has(parts[0]) && FREQUENT_GIVEN_NAME_SET.has(parts[1]);
  }
  return isDictionaryFullName(compact);
};

const readInputWorkbook = async (file: File) => {
  const bytes = await file.arrayBuffer();
  if (!bytes.byteLength) throw new Error("確認が必要：空のファイルです。");
  if (/\.csv$/iu.test(file.name)) {
    let text: string;
    try {
      text = new TextDecoder("utf-8", { fatal: true }).decode(bytes);
    } catch {
      text = new TextDecoder("shift_jis", { fatal: true }).decode(bytes);
    }
    // The supplied SVC template has CR-CR-LF endings. Keep logical blank rows.
    text = text.replace(/^\uFEFF/u, "").replace(/\r\r\n/gu, "\r\n");
    return XLSX.read(text, { type: "string", raw: true, FS: "," });
  }
  const signature = new Uint8Array(bytes, 0, Math.min(8, bytes.byteLength));
  const isZip = signature[0] === 0x50 && signature[1] === 0x4b;
  const isOle = [0xd0,0xcf,0x11,0xe0,0xa1,0xb1,0x1a,0xe1].every((b,i)=>signature[i]===b);
  if (!isZip && !isOle) throw new Error("確認が必要：拡張子とExcel形式が一致していません。ExcelまたはCSVとして保存し直してください。");
  return XLSX.read(bytes, { type: "array", cellDates: true, cellStyles: true, cellFormula: true });
};

const splitEntries = (value: string) =>
  Array.from(
    new Set(
      value
        .split(/[\n,、;；\t]+/u)
        .map((item) => item.trim())
        .filter((item) => item.length > 0),
    ),
  ).sort((a, b) => b.length - a.length);

const maskPreview = (value: string) => {
  if (!value) return "";
  if (value.length <= 12) return "●".repeat(value.length);
  return `●×${value.length}文字`;
};

const csvEscape = (value: string) => {
  const safe = /^[\s]*[=+@-]/u.test(value) ? "'" + value : value;
  return `"${safe.replaceAll('"', '""')}"`;
};
const compactName = (s: string) => s.replace(/[ 　]/gu, "").trim();
const escapePattern = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
const FAMILY_WORDS = new Set([...FALSE_NAME_WORDS, "お孫", "孫", "孫娘", "祖父", "祖母", "お兄", "お姉", "ご主人", "奥様", "叔父", "叔母", "義父", "義母", "義兄", "義姉", "義弟", "義妹", "次女", "次男", "三女", "三男", "お嫁", "皆", "皆さん", "おばあ", "おじい", "おかあ", "おとう", "おにい", "おねえ"]);


export default function Home() {
  const [file, setFile] = useState<File | null>(null);
  const [residentNames, setResidentNames] = useState("");
  const [staffNames, setStaffNames] = useState("");
  const [organizationNames, setOrganizationNames] = useState("");
  const [extraWords, setExtraWords] = useState("");
  const [preserveWords, setPreserveWords] = useState("");
  const runVersion = useRef(0);
  const [toggles, setToggles] = useState<Record<ToggleKey, boolean>>({
    contacts: true,
    addresses: true,
    headers: true,
    roleNames: true,
  });
  const [processing, setProcessing] = useState(false);
  const [audit, setAudit] = useState<AuditItem[]>([]);
  const [removals, setRemovals] = useState<RemovalItem[]>([]);
  const [downloadUrl, setDownloadUrl] = useState<string | null>(null);
  const [reportUrl, setReportUrl] = useState<string | null>(null);
  const [removalUrl, setRemovalUrl] = useState<string | null>(null);
  const [outputName, setOutputName] = useState("匿名化済みデータ.xlsx");
  const [error, setError] = useState("");

  const summary = useMemo(() => {
    const counts = new Map<RuleCategory, number>();
    audit.forEach((item) => counts.set(item.category, (counts.get(item.category) ?? 0) + 1));
    return Array.from(counts.entries());
  }, [audit]);

  const handleFile = (event: ChangeEvent<HTMLInputElement>) => {
    const nextFile = event.target.files?.[0] ?? null;
    setFile(nextFile);
    invalidateOutputs();
  };

  const updateCell = (
    sheetName: string,
    cellAddress: string,
    cell: XLSX.CellObject,
    nextValue: string,
    category: RuleCategory,
    reason: string,
    items: AuditItem[],
  ) => {
    const before = String(cell.v ?? "");
    if (!before || before === nextValue) return;
    cell.v = nextValue;
    cell.t = "s";
    delete cell.w;
    items.push({ sheet: sheetName, cell: cellAddress, category, before, after: nextValue, reason });
  };


  // Invalidate on every file/settings change, before reading a new file, and on errors.
  const invalidateOutputs = () => {
    runVersion.current += 1;
    [downloadUrl, reportUrl, removalUrl].forEach((url) => { if (url) URL.revokeObjectURL(url); });
    setDownloadUrl(null); setReportUrl(null); setRemovalUrl(null);
    setAudit([]); setRemovals([]); setError("");
  };

  const processFile = async () => {
    invalidateOutputs();
    const version = runVersion.current;
    if (!file) { setError("先にExcelまたはCSVファイルを選択してください。"); return; }
    setProcessing(true);
    try {
      if (!/\.(xlsx|xls|csv)$/iu.test(file.name)) throw new Error("確認が必要：対応するファイル形式を選択してください。");
      const input = await readInputWorkbook(file);
      if (version !== runVersion.current) return;
      if (!input.SheetNames.length) throw new Error("確認が必要：シートがありません。");
      if (input.Workbook?.Names?.length || input.SheetNames.some((n) =>
        Object.entries(input.Sheets[n]).some(([k, v]) => !k.startsWith("!") && Boolean((v as XLSX.CellObject).f)))) {
        throw new Error("数式または名前定義を含むExcelは処理対象外です。値のみのコピーで確認してください。");
      }
      const items: AuditItem[] = [];
      const removed: RemovalItem[] = [];
      const pending: Array<{sheet: string; cell: string; value: string}> = [];
      const counters: Record<string, number> = {};
      const mappings = new Map<string, string>();
      const label = (prefix: string, value: string) => {
        const key = prefix + ':' + compactName(value);
        if (!mappings.has(key)) {
          counters[prefix] = (counters[prefix] ?? 0) + 1;
          mappings.set(key, prefix + String(counters[prefix]).padStart(3, '0'));
        }
        return mappings.get(key)!;
      };
      type Alias = {word: string; category: RuleCategory; prefix: string};
      const aliases = new Map<string, Alias>();
      const addAlias = (word: string, category: RuleCategory, prefix: string) => {
        const key = compactName(word);
        if (!key) return;
        const previous = aliases.get(key);
        if (previous && previous.category !== category) throw new Error("確認が必要：同じ名称が異なる分類に登録されています。利用者名・職員名などの登録を確認してください。");
        aliases.set(key, {word:key, category, prefix});
      };
      ([ [residentNames, '利用者名', '利用者'], [staffNames, '職員名', '職員'],
        [organizationNames, '施設・組織名', '施設'], [extraWords, '識別子', '指定語'] ] as Array<[string,RuleCategory,string]>)
        .forEach(([text,category,prefix]) => splitEntries(text).forEach(w=>addAlias(w,category,prefix)));
      const preserved = new Set(splitEntries(preserveWords).map(compactName));
      if ([...preserved].some(w=>aliases.has(w))) throw new Error("確認が必要：同じ語が削除対象と保持対象に登録されています。");
      const family = (w: string) => FAMILY_WORDS.has(compactName(w)) || preserved.has(compactName(w));
      const record = (sheet:string, cell:string, category:RuleCategory, before:string, after:string, reason:string) => {
        items.push({sheet,cell,category,before,after,reason});
        removed.push({sheet,cell,category,detected:before,replacement:after,reason,confidence:'高',count:1});
      };

      // Create a new workbook; never serialize any original workbook metadata.
      const output = XLSX.utils.book_new();
      type Field = {category: RuleCategory; label: string};
      const fields = new Map<string, Field>();
      const headerCells = new Set<string>();
      input.SheetNames.forEach((oldName,index) => {
        const name = 'Sheet' + String(index+1).padStart(3,'0');
        const original = input.Sheets[oldName];
        const sheet: XLSX.WorkSheet = {};
        if (original['!ref']) sheet['!ref'] = original['!ref'];
        // Only values, standard date formats, cell extent, and merges survive.
        for (const [address, source] of Object.entries(original)) {
          if (address.startsWith('!')) continue;
          const c = source as XLSX.CellObject;
          if (c.v == null) continue;
          if (!['s','n','b','d'].includes(c.t)) throw new Error("確認が必要：エラー値など未対応のセルを含みます。");
          sheet[address] = {t:c.t, v:c.v};
          if (c.t === 'd') sheet[address].z = 'yyyy-mm-dd hh:mm:ss';
        }
        if (original['!merges']) sheet['!merges'] = original['!merges'].map(m=>({s:{...m.s},e:{...m.e}}));
        XLSX.utils.book_append_sheet(output,sheet,name);
        if (oldName !== name) record(name,'[シート名]','識別子',oldName,name,'シート名を連番化');
        if (!toggles.headers || !sheet['!ref']) return;
        const range = XLSX.utils.decode_range(sheet['!ref']);
        // Detect a table header once, before data. Do not interpret care text as labels.
        let tableRow = -1;
        for (let r=range.s.r; r<=Math.min(range.e.r, range.s.r+49); r++) {
          const cells = Array.from({length:range.e.c-range.s.c+1},(_,i)=>({c:i+range.s.c,
            text:String(sheet[XLSX.utils.encode_cell({r,c:i+range.s.c})]?.v ?? '').trim()}));
          const rules = cells.map(c=>({...c,rule:HEADER_RULES.find(h=>h.pattern.test(c.text))}));
          const hits = rules.filter(c=>c.rule);
          const occupied = cells.filter(c=>c.text);
          if (hits.length && (hits.length >= 2 || cells.some(c=>/^(記録内容|日付|日時|内容)$/u.test(c.text)) || occupied.length === 1)) {
            tableRow=r;
            for (const c of cells) headerCells.add(name+'!'+XLSX.utils.encode_cell({r,c:c.c}));
            const repeatedHeaders = new Set<number>();
            for (let row=r+1;row<=range.e.r;row++) {
              if(cells.every(h=>String(sheet[XLSX.utils.encode_cell({r:row,c:h.c})]?.v ?? '').trim()===h.text)) {
                repeatedHeaders.add(row);
                cells.forEach(h=>headerCells.add(name+'!'+XLSX.utils.encode_cell({r:row,c:h.c})));
              }
            }
            for (const h of hits) for (let row=r+1;row<=range.e.r;row++) {
              if(repeatedHeaders.has(row)) continue;
              const addr=XLSX.utils.encode_cell({r:row,c:h.c});
              if (String(sheet[addr]?.v ?? '').trim()) fields.set(name+'!'+addr,h.rule!);
            }
            break;
          }
          // A narrative-only table is also a boundary: later cells are data.
          if (cells.some(c=>c.text==='記録内容')) {tableRow=r; cells.forEach(c=>headerCells.add(name+'!'+XLSX.utils.encode_cell({r,c:c.c}))); break;}
        }
        // Explicit label/value forms only, before the table; never scan data rows.
        const end = tableRow<0 ? range.e.r : tableRow-1;
        for(let r=range.s.r;r<=end;r++) {
          const addr=XLSX.utils.encode_cell({r,c:range.s.c});
          const rule=HEADER_RULES.find(h=>h.pattern.test(String(sheet[addr]?.v ?? '').trim()));
          if (!rule) continue;
          const right=XLSX.utils.encode_cell({r,c:range.s.c+1});
          if (String(sheet[right]?.v ?? '').trim()) {
            headerCells.add(name+'!'+addr); fields.set(name+'!'+right,rule);
          }
        }
      });
      // Gather identities before changing any cell so narrative references share IDs.
      for (const [key,rule] of fields) {
        const [name,address] = key.split('!');
        const value=String(output.Sheets[name][address].v);
        if (rule.category==='利用者名'||rule.category==='職員名'||rule.category==='施設・組織名') addAlias(value,rule.category,rule.label);
      }
      const ordered = [...aliases.values()].sort((a,b)=>b.word.length-a.word.length);
      const rolePattern = NAME_ROLE_SUFFIXES.map(escapePattern).join('|');
      const contextPattern = NAME_CONTEXT_LABELS.map(escapePattern).join('|');
      for (const name of output.SheetNames) for (const [address,cell] of Object.entries(output.Sheets[name])) {
        if (address.startsWith('!') || headerCells.has(name+'!'+address)) continue;
        const c = cell as XLSX.CellObject;
        const field=fields.get(name+'!'+address);
        if (field) {
          const before=String(c.v); const after=label(field.label,before);
          c.t='s';c.v=after;delete c.z;
          record(name,address,field.category,before,after,'見出しで特定した列・欄'); continue;
        }
        if(typeof c.v !== 'string') continue;
        let value=c.v;
        // A private placeholder keeps replacements out of subsequent matching rules.
        if (/[\uE000-\uF8FF]/u.test(value)) throw new Error("確認が必要：外字を含むセルは事前確認が必要です。");
        const replacements: string[]=[];
        const take=(before:string,after:string,category:RuleCategory,reason:string) => {
          record(name,address,category,before,after,reason);
          return '\uE000'+(replacements.push(after)-1)+'\uE001';
        };
        if (ordered.length) {
          const pattern=new RegExp(ordered.map(a=>a.word.split('').map(escapePattern).join('[ 　]*')).join('|'),'gu');
          value=value.replace(pattern,(match:string,offset:number,all:string)=>{
            const a=aliases.get(compactName(match))!;
            // Short names require a boundary or personal context; 林 must not match 林檎.
            if (a.word.length<=2 && (a.category==='利用者名'||a.category==='職員名')) {
              const tail=all.slice(offset+match.length);
              const head=all.slice(0,offset);
              if (/^[一-龯々ぁ-んァ-ヶ]/u.test(tail) && !new RegExp('^(?:'+rolePattern+'|が|は|へ|に|と|を|の)').test(tail)) return match;
              if (/[一-龯々]$/u.test(head) && !/(?:本日|昨日|明日)$/u.test(head)) return match;
            }
            return take(match,label(a.prefix,a.word),a.category,'登録名称との一致');
          });
        }
        if(toggles.contacts) {
          value=value.replace(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/giu,m=>take(m,'[メール削除]','連絡先','メール形式'));
          value=value.replace(/(?<![\d-])0\d{1,4}[-‐ー ]?\d{1,4}[-‐ー ]?\d{3,4}(?![\d-])/gu,m=> {
            const n=m.replace(/\D/g,''); return n.length===10||n.length===11 ? take(m,'[電話番号削除]','連絡先','電話番号形式') : m;
          });
        }
        if(toggles.addresses) {
          value=value.replace(/(?:〒[ 　]*\d{3}[-‐ー]?\d{4}|(?<![\d-])\d{3}[-‐ー]\d{4})(?![\d-])/gu,m=>take(m,'[郵便番号削除]','住所','郵便番号形式'));
          // Prefecture-only mentions are not addresses. Stop before care prose.
          value=value.replace(/(?:東京都|北海道|京都府|大阪府|[一-龯]{2,3}県)[一-龯]{1,10}[市区町村](?:[一-龯]{1,10}[区町村])?[一-龯]{0,12}\d+(?:(?:丁目|番地?|号)[0-9]*|[-‐ー]\d+){0,6}/gu,m=>take(m,'[住所削除]','住所','番地まで含む住所形式'));
        }
        const candidate = (raw:string,allowSurname:boolean) => {
          const normalized=compactName(raw);
          if(family(normalized)) return raw;
          if(hasNameEvidence(raw,allowSurname)) return take(raw,label('氏名候補',normalized),'氏名候補','辞書と氏名文脈の一致');
          pending.push({sheet:name,cell:address,value:raw});
          return raw;
        };
        if(toggles.roleNames) {
          // Kanji/spaced candidates stop at particles, so 山田が対応 is not one name.
          value=value.replace(new RegExp('('+contextPattern+')([：:=＝][ 　]*)([一-龯々﨑髙]{1,10}(?:[ 　]+[一-龯々﨑髙]{1,5})?)','gu'),
            (_m,context:string,sep:string,raw:string)=>context+sep+candidate(raw,true));
          value=value.replace(new RegExp('([一-龯々﨑髙]{1,12}(?:[ 　]+[一-龯々﨑髙]{1,5})?)('+rolePattern+')(?![一-龯々])','gu'),
            (m:string,raw:string,role:string,offset:number,all:string)=>{
              let prefix='';
              const lead=raw.match(/^(本日|昨日|明日)/u);
              if(lead) {prefix=lead[0];raw=raw.slice(prefix.length);}
              // お母さん / お父様 and all family roles keep their meaning.
              if (family(m) || family(raw) || family((all[offset-1]==='お'?'お':'')+raw)) return m;
              return prefix+candidate(raw,true)+role;
            });
          value=value.replace(/[一-龯々﨑髙]{1,5}[ 　]+[一-龯々﨑髙]{1,5}/gu,raw=>hasNameEvidence(raw) ? candidate(raw,false) : raw);
          value=value.replace(/[一-龯々﨑髙]{3,12}/gu,raw=>hasNameEvidence(raw) ? candidate(raw,false) : raw);
          // Kana and Latin names with honorifics are review candidates, not ignored.
          value=value.replace(/([ァ-ヶー]{2,30}|[ぁ-ん]{2,12}|[A-Za-z]{2,}(?:[ ]+[A-Za-z]{2,})*)[ 　]*(様|さん|氏)/gu,
            (m:string,raw:string,role:string)=>family(raw) ? m : candidate(raw,false)+role);
        }
        c.v=value.replace(/\uE000(\d+)\uE001/gu,(_m,i:string)=>replacements[Number(i)]);
      }
      const reportRows=[['シート','セル','分類','置換前（マスク）','置換後（マスク）','根拠'],
        ...items.map(i=>[i.sheet,i.cell,i.category,maskPreview(i.before),maskPreview(i.after),i.reason])];
      const csv=(rows:unknown[][])=>'\uFEFF'+rows.map(r=>r.map(v=>csvEscape(String(v))).join(',')).join('\r\n');
      const sensitiveRows=[['取扱注意','原文を含む端末内の確認専用一覧です。共有しないでください。'],
        ['状態','シート','セル','原文','置換後','分類'],
        ...removed.map(r=>['置換',r.sheet,r.cell,r.detected,r.replacement,r.category]),
        ...pending.map(r=>['要確認',r.sheet,r.cell,r.value,'未処理','氏名候補'])];
      setRemovalUrl(URL.createObjectURL(new Blob([csv(sensitiveRows)],{type:'text/csv;charset=utf-8'})));
      setAudit(items);setRemovals(removed);
      if(pending.length) {
        setError(`確認が必要：${pending.length}件の未確定候補があります。確認専用一覧で確認し、氏名登録または保持する語に追加して再実行してください。Excelは出力していません。`);
        return;
      }
      const bytes=XLSX.write(output,{type:'array',bookType:'xlsx',bookSST:false});
      setDownloadUrl(URL.createObjectURL(new Blob([bytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})));
      setReportUrl(URL.createObjectURL(new Blob([csv(reportRows)],{type:'text/csv;charset=utf-8'})));
      setOutputName('介護記録_処理済み_要確認.xlsx');
    } catch(caught) {
      setError(caught instanceof Error && /^(数式|確認が必要)/u.test(caught.message) ? caught.message : 'ファイルを処理できませんでした。文字コード・保護・ファイル形式をご確認ください。');
    } finally {
      if(version===runVersion.current) setProcessing(false);
    }
  };

  return (
    <main>
      <header className="hero">
        <div className="hero__topline">
          <span className="brand-mark">介護記録</span>
          <span className="privacy-pill">ブラウザ内処理・データ送信なし</span>
        </div>
        <div className="hero__content">
          <div>
            <p className="eyebrow">R7年度 介護記録データ向け</p>
            <h1>匿名化チェックツール</h1>
            <p className="lead">
              Excel・CSV内の氏名、連絡先、住所を自動で置換し、確認用レポートと処理済みファイルを作成します。未確定の氏名候補がある場合は出力を止めます。
            </p>
          </div>
          <div className="trust-card" aria-label="データ取扱方針">
            <span className="trust-card__icon">✓</span>
            <div>
              <strong>ファイルは端末の外へ出ません</strong>
              <p>選択したデータは、この画面を開いているブラウザの中だけで処理されます。</p>
            </div>
          </div>
        </div>
      </header>

      <section className="workspace" aria-label="匿名化作業">
        <div className="step-card step-card--primary">
          <div className="step-heading">
            <span className="step-number">1</span>
            <div>
              <h2>ファイルを選ぶ</h2>
              <p>対応形式：.xlsx、.xls、.csv</p>
            </div>
          </div>
          <label className={`drop-zone ${file ? "drop-zone--ready" : ""}`}>
            <input disabled={processing} type="file" accept=".xlsx,.xls,.csv" onChange={handleFile} />
            <span className="drop-zone__symbol">＋</span>
            <strong>{file ? file.name : "ここを押してファイルを選択"}</strong>
            <small>{file ? `${(file.size / 1024).toFixed(1)} KB・準備完了` : "ファイルはアップロードされません"}</small>
          </label>
        </div>

        <div className="step-card">
          <div className="step-heading">
            <span className="step-number">2</span>
            <div>
              <h2>既知の名称を登録</h2>
              <p>1行に1件。カンマ区切りでも入力できます。</p>
            </div>
          </div>
          <div className="input-grid">
            <label>
              <span>利用者氏名</span>
              <textarea disabled={processing} value={residentNames} onChange={(event) => { invalidateOutputs(); setResidentNames(event.target.value); }} placeholder={"例：山田太郎\n佐藤花子"} />
            </label>
            <label>
              <span>職員氏名</span>
              <textarea disabled={processing} value={staffNames} onChange={(event) => { invalidateOutputs(); setStaffNames(event.target.value); }} placeholder={"例：鈴木一郎\n高橋美咲"} />
            </label>
            <label>
              <span>施設・病院・法人名</span>
              <textarea disabled={processing} value={organizationNames} onChange={(event) => { invalidateOutputs(); setOrganizationNames(event.target.value); }} placeholder={"例：〇〇苑\n△△病院"} />
            </label>
            <label>
              <span>その他の削除語・番号</span>
              <textarea disabled={processing} value={extraWords} onChange={(event) => { invalidateOutputs(); setExtraWords(event.target.value); }} placeholder={"例：独自の利用者番号\n固有の部署名"} />
            </label>
            <label>
              <span>確認して保持する語（氏名は登録しない）</span>
              <textarea disabled={processing} value={preserveWords} onChange={(event) => { invalidateOutputs(); setPreserveWords(event.target.value); }} placeholder="未確定候補が一般語だった場合のみ入力" />
            </label>
          </div>
        </div>

        <div className="step-card options-card">
          <div className="step-heading">
            <span className="step-number">3</span>
            <div>
              <h2>自動検出ルール</h2>
              <p>安全のため、初期状態ではすべて有効です。</p>
            </div>
          </div>
          <div className="toggle-list">
            {[
              ["headers", "記入者・日直・夜間オンコール等の欄", "表の氏名列・明示的な記入欄を仮番号へ置換"],
              ["roleNames", "氏名と思われる表現", `頻出人名辞書（${FREQUENT_SURNAMES.length}姓・${FREQUENT_GIVEN_NAMES.length}名）と文脈で候補化`],
              ["contacts", "電話番号・メールアドレス", "一般的な連絡先形式を削除"],
              ["addresses", "郵便番号・住所", "番地まで含む住所形式を削除"],
            ].map(([key, title, detail]) => (
              <label className="toggle-row" key={key}>
                <input
                  type="checkbox"
                  checked={toggles[key as ToggleKey]}
                  disabled={processing}
                  onChange={(event) => { invalidateOutputs(); setToggles((current) => ({ ...current, [key]: event.target.checked })); }}
                />
                <span className="toggle-ui" aria-hidden="true" />
                <span>
                  <strong>{title}</strong>
                  <small>{detail}</small>
                </span>
              </label>
            ))}
          </div>
          <p className="sensitive-note">出力は値のみです。シート名は連番にし、コメント、リンク、書式、作成者などの内部情報を除去します。日付・数値とセル位置は保持します。数式・名前定義は処理対象外です。検出ルールを無効にした項目は残ります。</p>
          <button className="process-button" type="button" onClick={processFile} disabled={!file || processing}>
            {processing ? "匿名化処理中…" : "匿名化を実行"}
            <span aria-hidden="true">→</span>
          </button>
          {error && <p className="error-message" role="alert">{error}</p>}
        </div>
      </section>

      {(downloadUrl || removalUrl) && (
        <section className="results" aria-live="polite">
          <div className="results__heading">
            <div>
              <p className="eyebrow">{downloadUrl ? "処理結果・共有前に要確認" : "未確定候補の確認が必要"}</p>
              <h2>{audit.length}か所を置換しました（共有前の確認が必要です）</h2>
              <p>{removals.length}件の検出内容を、削除候補一覧で確認できます。</p>
            </div>
            <div className="result-actions">
              {downloadUrl && <a className="download-button" href={downloadUrl} download={outputName}>処理済みExcelを保存（要確認）</a>}
              {reportUrl && <a className="report-button" href={reportUrl} download="匿名化チェックレポート.csv">確認レポートを保存</a>}
              {removalUrl && <a className="removal-button" href={removalUrl} download="検出・削除候補一覧_要取扱注意.csv">削除候補一覧を保存</a>}
            </div>
          </div>
          <p className="sensitive-note"><strong>取扱注意：</strong>匿名化前の文字列は画面には表示しません。「削除候補一覧」をダウンロードした場合だけ確認できます。このCSVは内容確認用にだけ使用し、匿名化済みデータと一緒に共有しないでください。</p>
          <div className="summary-grid">
            {summary.map(([category, count]) => (
              <div className="summary-item" key={category}>
                <span>{category}</span>
                <strong>{count}<small>件</small></strong>
              </div>
            ))}
          </div>
          <div className="audit-table-wrap">
            <table>
              <thead>
                <tr><th>場所</th><th>分類</th><th>置換前</th><th>置換後</th><th>検出根拠</th></tr>
              </thead>
              <tbody>
                {audit.slice(0, 80).map((item, index) => (
                  <tr key={`${item.sheet}-${item.cell}-${index}`}>
                    <td><strong>{item.sheet}</strong><span>{item.cell}</span></td>
                    <td><span className="category-tag">{item.category}</span></td>
                    <td>{maskPreview(item.before)}</td>
                    <td>{maskPreview(item.after)}</td>
                    <td>{item.reason}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          {audit.length > 80 && <p className="table-note">画面には先頭80件を表示しています。全件は確認レポートに記録されています。</p>}
        </section>
      )}

      <section className="rules-section">
        <div>
          <p className="eyebrow">処理対象と確認事項</p>
          <h2>介護記録に合わせた匿名化パターン</h2>
        </div>
        <div className="rule-grid">
          <article><span>01</span><h3>既知の個人名</h3><p>利用者名・職員名を安定した仮番号に置換。同じ氏名は全シートで同じ番号になります。</p></article>
          <article><span>02</span><h3>欄位置から分かる氏名</h3><p>記入者、日直、夜間オンコール、早番・遅番総括など、表の対象列と明示的な記入欄を検出します。</p></article>
          <article><span>03</span><h3>氏名と思われる表現</h3><p>敬称や空白だけでは置換せず、人名辞書と照合します。未確定候補は確認まで出力を止めます。候補として検出されない氏名もあるため、既知の名称の登録と最終確認が必要です。家族呼称と一般語は残します。</p></article>
          <article><span>04</span><h3>連絡先と住所</h3><p>電話番号、メール、郵便番号、番地まで含む住所形式を削除します。</p></article>
          <article><span>05</span><h3>施設・医療機関名</h3><p>登録された施設、病院、法人名を施設番号に置換し、施設が特定されることを防ぎます。</p></article>
          <article><span>06</span><h3>独自の識別情報</h3><p>施設固有の番号や部署名などを追加登録して、標準ルールで拾えない情報を補います。</p></article>
        </div>
      </section>

      <footer>
        <strong>重要</strong>
        <p>自動処理だけで100%の匿名化を保証するものではありません。確認レポートと原本を照合し、氏名や固有情報が残っていないことを善光総研側で最終確認してから共有してください。人名候補には、一般名詞との重複を除外した<a href="/licenses/IPADIC.txt" target="_blank" rel="noreferrer">IPADIC（NAIST-2003ライセンス）</a>の頻出語を利用しています。</p>
      </footer>
    </main>
  );
}
