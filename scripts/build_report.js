/*
 * build_report.js — 把结构化的 content.json 渲染成排版好的《战略洞察报告》Word 文档
 *
 * 用法：
 *   export NODE_PATH=$(npm root -g)
 *   node build_report.js <content.json 路径> <输出 .docx 路径>
 *
 * 依赖：npm 全局包 docx（若缺：npm install -g docx）
 *
 * ============================ content.json 数据结构 ============================
 * 所有字段都可选；提供了就渲染，没提供就跳过。按需填充，缺省的章节自动省略。
 *
 * {
 *   "title": "主标题，如 觉群基金会·战略洞察分享报告",
 *   "subtitle": "副标题，如 从「小打小闹」到「专业化品牌」",
 *   "org": "机构名，如 上海觉群文教基金会",
 *   "meta": [["会议名称","..."],["召开时间","..."],["会议类型","..."]],  // 封面信息表，[标签,内容] 数组
 *   "note": "封面下方一句说明（可选）",
 *
 *   "executive_summary": {            // 执行摘要
 *     "scqa": [                        // 决策型用 S-C-Q-A；沟通型可只给 paragraphs
 *       ["背景（S）","..."],
 *       ["冲突（C）","..."],
 *       ["问题（Q）","..."],
 *       ["答案（A）","..."]
 *     ],
 *     "paragraphs": ["普通段落，沟通型摘要或补充说明放这里"],
 *     "conclusions": ["顶层结论1","顶层结论2", ...]   // N 条顶层结论，每条一句
 *   },
 *
 *   "mainline": {                     // 战略主线（可选独立章）
 *     "paragraphs": ["..."],
 *     "quotes": ["会议原话1","会议原话2"]   // 渲染为引用块
 *   },
 *
 *   "issues": [                       // 议题数组（三段式）
 *     {
 *       "name": "3.1 一碗长寿面·养老旗舰项目",
 *       "positioning": "议题定位一句话（可选）",
 *       "status": ["现状要点1","现状要点2"],            // 现状（数组=要点列表）
 *       "decisions": ["关键决策1","关键决策2"],          // 关键决策与方向
 *       "implication": "▸ 战略含义 一句话",
 *       "quote": "本议题的会议原话（可选）"
 *     }
 *   ],
 *
 *   "comparisons": [                  // 对照表（从→到 或 主体对照），可多张
 *     {
 *       "title": "「从→到」六维模式切换",
 *       "headers": ["维度","旧模式","新模式"],
 *       "rows": [["项目定位","零散活动","旗舰品牌"], ...]
 *     }
 *   ],
 *
 *   "insights": [                     // 横向洞察（可选）
 *     {"title":"洞察1｜专业化是唯一壁垒","body":"..."}
 *   ],
 *
 *   "decisions_table": {              // 已拍板决策表（可选）
 *     "headers": ["决策事项","结论与要点"],
 *     "rows": [["养老培训方案","采组合拳..."], ...]
 *   },
 *
 *   "roadmap": {                      // 行动路线图（可选）
 *     "hard_deadlines": ["两条硬时间线说明..."],   // 加粗强调框
 *     "headers": ["任务","责任人","时间节点","关联议题"],
 *     "rows": [["...","...","...","..."], ...]
 *   },
 *
 *   "risks": {                        // 风险/张力/待决（可选）
 *     "tensions": ["战略张力1","战略张力2"],
 *     "open_questions": ["待决问题1","待决问题2"],
 *     "red_lines": ["合规红线1","合规红线2"]
 *   },
 *
 *   "appendix": {                     // 信息核验附录（可选）
 *     "intro": "附录说明，申明以原始录音为准",
 *     "sections": [
 *       {"title":"A. 人名（待核）","items":["曙东法师（或作…）","茂茂（或作…）"]},
 *       {"title":"B. 关键数字（待核）","rows":[["年度筹资目标","1000万+"], ...]}
 *     ]
 *   },
 *
 *   "footer_left": "页脚左侧文字，默认 内部资料",
 *   "footer_center": "页脚中间文字，默认 战略洞察报告"
 * }
 * ============================================================================
 */

const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, LevelFormat, HeadingLevel, BorderStyle, WidthType,
  ShadingType, TableOfContents, PageNumber, Header, Footer, TabStopType,
  PageBreak
} = require("docx");

// ---- 配色 ----
const NAVY="1F3864", BLUE="2E75B6", LBLUE="D5E8F0", GREY="7F7F7F",
      LGREY="F2F2F2", GOLD="BF8F00", LGOLD="FBF1D9", GREEN="548235",
      LGREEN="E2EFD9", RED="C00000", LRED="FBE4E4";
const border = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const borders = { top: border, bottom: border, left: border, right: border };
const cellMargins = { top: 80, bottom: 80, left: 120, right: 120 };
const CW = 9360; // 内容宽度（US Letter 1英寸边距）

// ---- 工具函数 ----
function t(text, opts={}) { return new TextRun({ text: String(text), ...opts }); }
function p(children, opts={}) {
  if (typeof children === "string") children = [t(children)];
  return new Paragraph({ children, spacing:{ after:120, line:276 }, ...opts });
}
function h1(text){ return new Paragraph({ heading:HeadingLevel.HEADING_1, children:[t(text)] }); }
function h2(text){ return new Paragraph({ heading:HeadingLevel.HEADING_2, children:[t(text)] }); }
function h3(text){ return new Paragraph({ heading:HeadingLevel.HEADING_3, children:[t(text)] }); }
function bullet(text){
  const kids = typeof text==="string" ? [t(text)] : text;
  return new Paragraph({ numbering:{reference:"bullets",level:0}, children:kids, spacing:{after:60,line:276} });
}
function spacer(){ return new Paragraph({ children:[t("")], spacing:{after:80} }); }
function quoteBlock(text){
  return new Paragraph({
    children:[t("「"+text+"」", { italics:true, size:21, color:"404040" })],
    spacing:{after:80, line:276}, indent:{left:480},
    border:{ left:{ style:BorderStyle.SINGLE, size:18, color:BLUE, space:8 } }
  });
}
function callout(title, body, fill, bar){
  const kids=[];
  if(title) kids.push(new Paragraph({ children:[t(title,{bold:true,color:bar,size:22})], spacing:{after:60} }));
  (Array.isArray(body)?body:[body]).forEach(line=>{
    kids.push(new Paragraph({ children:[t(line,{size:21})], spacing:{after:40,line:264} }));
  });
  return new Table({
    width:{size:CW,type:WidthType.DXA}, columnWidths:[CW],
    rows:[new TableRow({ children:[new TableCell({
      width:{size:CW,type:WidthType.DXA},
      shading:{fill,type:ShadingType.CLEAR},
      margins:{top:120,bottom:120,left:160,right:160},
      borders:{ top:{style:BorderStyle.SINGLE,size:1,color:fill}, bottom:{style:BorderStyle.SINGLE,size:1,color:fill}, right:{style:BorderStyle.SINGLE,size:1,color:fill}, left:{style:BorderStyle.SINGLE,size:24,color:bar} },
      children:kids
    })] })]
  });
}
function hCell(text,w){
  return new TableCell({ width:{size:w,type:WidthType.DXA}, borders, margins:cellMargins,
    shading:{fill:NAVY,type:ShadingType.CLEAR},
    children:[new Paragraph({ children:[t(text,{bold:true,color:"FFFFFF",size:21})] })] });
}
function dCell(text,w,opts={}){
  const arr = Array.isArray(text)?text:[text];
  const kids = arr.map(x=>new Paragraph({ children:[t(x,{size:21,bold:opts.bold})], spacing:{after:20,line:260} }));
  return new TableCell({ width:{size:w,type:WidthType.DXA}, borders, margins:cellMargins,
    shading:opts.fill?{fill:opts.fill,type:ShadingType.CLEAR}:undefined, children:kids });
}
// 自动均分列宽的表格
function autoTable(headers, rows){
  const n = headers.length;
  const base = Math.floor(CW/n);
  const widths = Array(n).fill(base);
  widths[n-1] = CW - base*(n-1); // 末列吃掉余数
  const trs = [new TableRow({ tableHeader:true, children: headers.map((h,i)=>hCell(h,widths[i])) })];
  rows.forEach((r,ri)=>{
    const fill = ri%2===1 ? LGREY : undefined;
    trs.push(new TableRow({ children: r.map((c,i)=>dCell(c,widths[i],{fill, bold:i===0 && String(c).length<18})) }));
  });
  return new Table({ width:{size:CW,type:WidthType.DXA}, columnWidths:widths, rows:trs });
}

// ---- 主流程 ----
function build(data){
  const C = [];

  // 封面
  if(data.org) C.push(new Paragraph({ spacing:{before:1400,after:0}, children:[t(data.org,{bold:true,size:28,color:GREY})] }));
  C.push(new Paragraph({ spacing:{after:120}, border:{bottom:{style:BorderStyle.SINGLE,size:12,color:BLUE,space:6}}, children:[t("")] }));
  C.push(new Paragraph({ spacing:{before:200,after:120}, children:[t(data.title||"战略洞察分享报告",{bold:true,size:48,color:NAVY})] }));
  if(data.subtitle) C.push(new Paragraph({ spacing:{after:300}, children:[t(data.subtitle,{bold:true,size:30,color:BLUE})] }));
  if(Array.isArray(data.meta) && data.meta.length){
    C.push(spacer());
    C.push(autoTable(["会议要素","内　容"], data.meta));
  }
  if(data.note) C.push(new Paragraph({ spacing:{before:200}, children:[t(data.note,{italics:true,size:20,color:GREY})] }));
  C.push(new Paragraph({ children:[new PageBreak()] }));

  // 目录
  C.push(h1("目　录"));
  C.push(p([t("（页码如显示为占位符，请在 Word 中全选后按 F9 更新域。）",{size:20,color:GREY,italics:true})]));
  C.push(new TableOfContents("目录",{ hyperlink:true, headingStyleRange:"1-2" }));
  C.push(new Paragraph({ children:[new PageBreak()] }));

  let sec = 0;
  const num = ()=>"一二三四五六七八九十"[sec++] || (sec);

  // 执行摘要
  if(data.executive_summary){
    const es = data.executive_summary;
    C.push(h1(num()+"、执行摘要"));
    if(Array.isArray(es.scqa) && es.scqa.length){
      es.scqa.forEach(([label,body])=>{
        C.push(p([t(label+"：",{bold:true,color:NAVY,size:22}), t(body,{size:22})]));
      });
    }
    (es.paragraphs||[]).forEach(par=>C.push(p([t(par,{size:22})])));
    if(Array.isArray(es.conclusions) && es.conclusions.length){
      C.push(h3("顶层结论"));
      es.conclusions.forEach(c=>C.push(bullet([t(c,{size:21})])));
    }
    C.push(new Paragraph({ children:[new PageBreak()] }));
  }

  // 战略主线
  if(data.mainline){
    C.push(h1(num()+"、战略主线"));
    (data.mainline.paragraphs||[]).forEach(par=>C.push(p([t(par,{size:22})])));
    (data.mainline.quotes||[]).forEach(q=>C.push(quoteBlock(q)));
    C.push(new Paragraph({ children:[new PageBreak()] }));
  }

  // 议题
  if(Array.isArray(data.issues) && data.issues.length){
    C.push(h1(num()+"、议题深度剖析"));
    data.issues.forEach(iss=>{
      C.push(h2(iss.name));
      if(iss.positioning) C.push(p([t("议题定位：",{bold:true,color:BLUE,size:21}), t(iss.positioning,{size:21})]));
      if(iss.status){
        C.push(h3("现状"));
        (Array.isArray(iss.status)?iss.status:[iss.status]).forEach(s=>C.push(bullet([t(s,{size:21})])));
      }
      if(iss.decisions){
        C.push(h3("关键决策与方向"));
        (Array.isArray(iss.decisions)?iss.decisions:[iss.decisions]).forEach(d=>C.push(bullet([t(d,{size:21})])));
      }
      if(iss.quote) C.push(quoteBlock(iss.quote));
      if(iss.implication) C.push(callout("▸ 战略含义", iss.implication, LBLUE, BLUE));
      C.push(spacer());
    });
    C.push(new Paragraph({ children:[new PageBreak()] }));
  }

  // 对照表
  if(Array.isArray(data.comparisons) && data.comparisons.length){
    C.push(h1(num()+"、关键对照"));
    data.comparisons.forEach(cmp=>{
      if(cmp.title) C.push(h2(cmp.title));
      C.push(autoTable(cmp.headers, cmp.rows));
      C.push(spacer());
    });
    C.push(new Paragraph({ children:[new PageBreak()] }));
  }

  // 横向洞察
  if(Array.isArray(data.insights) && data.insights.length){
    C.push(h1(num()+"、横向战略洞察"));
    data.insights.forEach(ins=>{
      C.push(h3(ins.title));
      C.push(p([t(ins.body,{size:21})]));
    });
    C.push(new Paragraph({ children:[new PageBreak()] }));
  }

  // 决策清单 + 路线图
  if(data.decisions_table || data.roadmap){
    C.push(h1(num()+"、决策清单与行动路线图"));
    if(data.decisions_table){
      C.push(h2("已拍板决策"));
      C.push(autoTable(data.decisions_table.headers, data.decisions_table.rows));
      C.push(spacer());
    }
    if(data.roadmap){
      C.push(h2("行动路线图"));
      if(Array.isArray(data.roadmap.hard_deadlines) && data.roadmap.hard_deadlines.length){
        C.push(callout("⏱ 硬时间线", data.roadmap.hard_deadlines, LGOLD, GOLD));
        C.push(spacer());
      }
      if(data.roadmap.headers) C.push(autoTable(data.roadmap.headers, data.roadmap.rows));
    }
    C.push(new Paragraph({ children:[new PageBreak()] }));
  }

  // 风险、张力与待决
  if(data.risks){
    C.push(h1(num()+"、风险、张力与待决问题"));
    const r = data.risks;
    if(Array.isArray(r.tensions) && r.tensions.length){
      C.push(h3("战略张力"));
      r.tensions.forEach(x=>C.push(bullet([t(x,{size:21})])));
    }
    if(Array.isArray(r.open_questions) && r.open_questions.length){
      C.push(h3("待决问题（Open Questions）"));
      r.open_questions.forEach(x=>C.push(bullet([t(x,{size:21})])));
    }
    if(Array.isArray(r.red_lines) && r.red_lines.length){
      C.push(callout("⚠ 合规红线（不可逾越）", r.red_lines, LRED, RED));
    }
    C.push(new Paragraph({ children:[new PageBreak()] }));
  }

  // 附录
  if(data.appendix){
    C.push(h1(num()+"、附录：信息核验提示"));
    if(data.appendix.intro) C.push(p([t(data.appendix.intro,{size:21}), t("以原始录音为准，不以转写为准。",{bold:true,color:RED,size:21})]));
    (data.appendix.sections||[]).forEach(sec=>{
      C.push(h3(sec.title));
      if(Array.isArray(sec.items)) sec.items.forEach(it=>C.push(bullet([t(it,{size:21})])));
      if(Array.isArray(sec.rows)) C.push(autoTable(["指标 / 口径","数值（待核）"], sec.rows));
    });
  }

  return C;
}

// ---- Document 装配 ----
function makeDoc(children, data){
  return new Document({
    creator:"meeting-to-strategy skill",
    title:data.title||"战略洞察报告",
    styles:{
      default:{ document:{ run:{ font:"Microsoft YaHei", size:22 } } },
      paragraphStyles:[
        { id:"Heading1", name:"Heading 1", basedOn:"Normal", next:"Normal", quickFormat:true,
          run:{ size:32, bold:true, font:"Microsoft YaHei", color:NAVY },
          paragraph:{ spacing:{before:280,after:160}, outlineLevel:0, border:{bottom:{style:BorderStyle.SINGLE,size:8,color:BLUE,space:4}} } },
        { id:"Heading2", name:"Heading 2", basedOn:"Normal", next:"Normal", quickFormat:true,
          run:{ size:26, bold:true, font:"Microsoft YaHei", color:BLUE },
          paragraph:{ spacing:{before:220,after:120}, outlineLevel:1 } },
        { id:"Heading3", name:"Heading 3", basedOn:"Normal", next:"Normal", quickFormat:true,
          run:{ size:23, bold:true, font:"Microsoft YaHei", color:"404040" },
          paragraph:{ spacing:{before:160,after:80}, outlineLevel:2 } },
      ]
    },
    numbering:{ config:[
      { reference:"bullets", levels:[
        { level:0, format:LevelFormat.BULLET, text:"•", alignment:AlignmentType.LEFT,
          style:{ run:{color:BLUE}, paragraph:{ indent:{left:600,hanging:280} } } },
      ]},
    ]},
    sections:[{
      properties:{ page:{ size:{width:12240,height:15840}, margin:{top:1440,right:1440,bottom:1440,left:1440} } },
      headers:{ default:new Header({ children:[new Paragraph({ alignment:AlignmentType.RIGHT, spacing:{after:0},
        border:{bottom:{style:BorderStyle.SINGLE,size:4,color:"D9D9D9",space:2}},
        children:[t(data.title||"战略洞察报告",{size:16,color:GREY})] })] }) },
      footers:{ default:new Footer({ children:[new Paragraph({
        tabStops:[{type:TabStopType.CENTER,position:4680},{type:TabStopType.RIGHT,position:9360}],
        border:{top:{style:BorderStyle.SINGLE,size:4,color:"D9D9D9",space:2}},
        children:[ t(data.footer_left||"内部资料",{size:16,color:GREY}),
                   t("\t"+(data.footer_center||"战略洞察报告"),{size:16,color:GREY}),
                   new TextRun({ children:["\t第 ",PageNumber.CURRENT," 页 / 共 ",PageNumber.TOTAL_PAGES," 页"], size:16, color:GREY }) ]
      })] }) },
      children
    }]
  });
}

// ---- 入口 ----
const [,, jsonPath, outPath] = process.argv;
if(!jsonPath || !outPath){
  console.error("用法: node build_report.js <content.json> <output.docx>");
  process.exit(1);
}
const data = JSON.parse(fs.readFileSync(jsonPath, "utf-8"));
const children = build(data);
const doc = makeDoc(children, data);
Packer.toBuffer(doc).then(buf=>{
  fs.writeFileSync(outPath, buf);
  console.log("已生成:", outPath, "(", buf.length, "字节 )");
});
