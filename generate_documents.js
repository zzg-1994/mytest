const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, BorderStyle, WidthType, ShadingType
} = require('docx');
const fs = require('fs');

const CJK_FONT = { ascii: "Arial", hAnsi: "Arial", eastAsia: "Microsoft YaHei" };
const LQ = '\u201c'; // left Chinese quote "
const RQ = '\u201d'; // right Chinese quote "

// ===================== 通用样式 =====================
function baseRun(text, opts = {}) {
  return new TextRun({
    text,
    font: CJK_FONT,
    size: opts.size || 24,
    bold: opts.bold || false,
    color: opts.color || "000000",
    italics: opts.italics || false,
  });
}

function bodyPara(text, opts = {}) {
  return new Paragraph({
    spacing: { before: opts.before || 120, after: opts.after || 120, line: 360 },
    indent: opts.indent !== false ? { firstLine: 480 } : undefined,
    alignment: opts.alignment || AlignmentType.JUSTIFIED,
    children: [baseRun(text, { size: 24, ...opts })],
  });
}

function heading1(text) {
  return new Paragraph({
    spacing: { before: 200, after: 200 },
    alignment: AlignmentType.CENTER,
    children: [baseRun(text, { size: 36, bold: true })],
  });
}

function heading2(text) {
  return new Paragraph({
    spacing: { before: 160, after: 120 },
    alignment: AlignmentType.LEFT,
    children: [baseRun(text, { size: 26, bold: true })],
  });
}

function sectionNumber(num, text) {
  return new Paragraph({
    spacing: { before: 160, after: 100, line: 360 },
    indent: { left: 480 },
    children: [
      baseRun(num + " ", { size: 24, bold: true }),
      baseRun(text, { size: 24 }),
    ],
  });
}

function emptyLine() {
  return new Paragraph({ spacing: { before: 60, after: 60 }, children: [baseRun("")] });
}

function signBlock(label) {
  return new Paragraph({
    spacing: { before: 200, after: 80 },
    alignment: AlignmentType.RIGHT,
    children: [baseRun(label, { size: 24 })],
  });
}

function signLine(name) {
  return new Paragraph({
    spacing: { before: 80, after: 80 },
    alignment: AlignmentType.RIGHT,
    children: [
      baseRun(name, { size: 24 }),
      baseRun("：__________________", { size: 24 }),
    ],
  });
}

// ===================== 文档一：解除通知书 =====================
function createTerminationNotice() {
  const doc = new Document({
    styles: {
      default: { document: { run: { font: CJK_FONT, size: 24 } } },
    },
    sections: [{
      properties: {
        page: {
          size: { width: 11906, height: 16838 },
          margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
        }
      },
      children: [
        heading1("商铺租赁合同解除通知书"),
        emptyLine(),
        emptyLine(),
        bodyPara("致 [甲方名称/出租方全称]：", { indent: false, bold: true }),
        emptyLine(),
        bodyPara(`贵方与我方（以下简称${LQ}乙方${RQ}）于二〇二四年 ____ 月 ____ 日签订了《商铺租赁合同》（合同编号：__________________，以下简称${LQ}原合同${RQ}）。根据原合同第九条第7点之约定，乙方因自身经营规划调整，现正式向贵方提出解除原合同。`),
        emptyLine(),
        heading2("一、解除依据"),
        bodyPara(`根据原合同第九条第7款明确约定：${LQ}乙方单方提出解除此合同，应提前三个月向甲方书面提出，并支付提出解除此合同之日起后三个月的租金。甲方收到乙方关于解除此合同的书面通知的同时，此合同解除，乙方应在三个月内撤场。${RQ}本次解除系乙方依据合同约定行使单方解除权。`),
        emptyLine(),
        heading2("二、解除安排"),
        sectionNumber("1、", "合同解除日：贵方收到本通知书之日，原合同即告解除。"),
        sectionNumber("2、", "撤场期限：我方将于收到贵方确认回复之日起三个月内完成全部撤场工作，预计最终撤场日期为：______年______月______日。"),
        sectionNumber("3、", "违约金支付：我方将按照原合同约定，向贵方支付自本通知书发出之日起三个月的租金作为解除违约金，计人民币 ____________ 元（大写：__________________圆整），于 ______年______月______日前支付至合同约定账户。"),
        emptyLine(),
        heading2("三、关于已转租商铺的特别说明（依据合同第五条第4点）"),
        bodyPara(`原合同第五条第4点明确约定：${LQ}如在合同期内由于乙方原因而造成本合同终止（不含转租），乙方所缴纳保证金不予退还，乙方分租商家由甲方接收。${RQ}`),
        emptyLine(),
        bodyPara("鉴于我方已将部分承租商铺进行了合法转租，为妥善保障各方权益，我方将同步向贵方提交："),
        sectionNumber("（1）", "全部转租合同副本及次承租人清单；"),
        sectionNumber("（2）", "《转租合同权利义务转让协议》，将我方与次承租人的全部权利义务转让给贵方；"),
        sectionNumber("（3）", "各次承租人书面同意转让的函件。"),
        emptyLine(),
        bodyPara("我方诚意按照原合同约定由贵方接收上述分租商家，以便平稳过渡。恳请贵方在收到上述文件后 ________ 日内给予书面回复，确认接收方案。"),
        emptyLine(),
        heading2("四、撤场及交接"),
        bodyPara("撤场时，我方将严格遵守原合同第九条第8款的约定：仅带走租赁区域内可移动物品，不得拆除固定在房屋、墙面或地面上的物品。撤场完成后，双方将共同对商铺进行验收交接，并签署交接确认书。"),
        emptyLine(),
        heading2("五、后续事宜"),
        bodyPara("1、 我方已结清截至 ______年______月______日 的全部租金、水电费及其他费用；"),
        bodyPara("2、 贵方应在我方完成全部撤场交接、缴清所有费用后，按照原合同约定办理相关手续；"),
        bodyPara("3、 如贵方对本通知有任何疑问或异议，恳请在收到本通知书后七日内以书面形式与我方联系协商。"),
        emptyLine(),
        bodyPara("我方真诚希望与贵方友好协商，妥善解决合同解除及转租合同转让事宜，避免任何一方蒙受不必要的损失。期待贵方的积极回应。", { indent: false }),
        emptyLine(), emptyLine(),
        signBlock("乙方（盖章）：____________________"),
        signLine("法定代表人/授权代表（签字）"),
        signBlock("日期：______年______月______日"),
        emptyLine(),
        signBlock("甲方签收（盖章）：____________________"),
        signLine("签收人（签字）"),
        signBlock("签收日期：______年______月______日"),
        emptyLine(),
        new Paragraph({ spacing: { before: 160 }, children: [baseRun("【附件清单】", { size: 22, bold: true })] }),
        new Paragraph({ children: [baseRun("1.  原《商铺租赁合同》复印件", { size: 22 })] }),
        new Paragraph({ children: [baseRun("2.  全部转租合同副本", { size: 22 })] }),
        new Paragraph({ children: [baseRun("3.  次承租人清单及联系方式", { size: 22 })] }),
        new Paragraph({ children: [baseRun("4.  《转租合同权利义务转让协议》（另附）", { size: 22 })] }),
      ]
    }]
  });
  return doc;
}

// ===================== 文档二：转租合同转让协议 =====================
function createTransferAgreement() {
  const border = { style: BorderStyle.SINGLE, size: 1, color: "999999" };
  const borders = { top: border, bottom: border, left: border, right: border };
  const headerShading = { fill: "D5E8F0", type: ShadingType.CLEAR };

  function makeSubtenantTable() {
    const headerRow = new TableRow({
      cantSplit: true,
      children: [
        new TableCell({ borders, shading: headerShading, width: { size: 600, type: WidthType.DXA }, margins: { top: 60, bottom: 60, left: 80, right: 80 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [baseRun("序号", { size: 22, bold: true })] })] }),
        new TableCell({ borders, shading: headerShading, width: { size: 1800, type: WidthType.DXA }, margins: { top: 60, bottom: 60, left: 80, right: 80 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [baseRun("次承租人", { size: 22, bold: true })] })] }),
        new TableCell({ borders, shading: headerShading, width: { size: 1400, type: WidthType.DXA }, margins: { top: 60, bottom: 60, left: 80, right: 80 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [baseRun("商铺位置", { size: 22, bold: true })] })] }),
        new TableCell({ borders, shading: headerShading, width: { size: 1200, type: WidthType.DXA }, margins: { top: 60, bottom: 60, left: 80, right: 80 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [baseRun("到期日", { size: 22, bold: true })] })] }),
        new TableCell({ borders, shading: headerShading, width: { size: 1400, type: WidthType.DXA }, margins: { top: 60, bottom: 60, left: 80, right: 80 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [baseRun("押金金额", { size: 22, bold: true })] })] }),
        new TableCell({ borders, shading: headerShading, width: { size: 1400, type: WidthType.DXA }, margins: { top: 60, bottom: 60, left: 80, right: 80 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [baseRun("联系电话", { size: 22, bold: true })] })] }),
        new TableCell({ borders, shading: headerShading, width: { size: 2226, type: WidthType.DXA }, margins: { top: 60, bottom: 60, left: 80, right: 80 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [baseRun("备注", { size: 22, bold: true })] })] }),
      ]
    });

    const dataRows = Array.from({ length: 5 }, (_, i) => new TableRow({
      cantSplit: true,
      children: [
        new TableCell({ borders, width: { size: 600, type: WidthType.DXA }, margins: { top: 60, bottom: 60, left: 80, right: 80 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [baseRun(String(i + 1), { size: 22 })] })] }),
        new TableCell({ borders, width: { size: 1800, type: WidthType.DXA }, margins: { top: 60, bottom: 60, left: 80, right: 80 }, children: [new Paragraph({ children: [baseRun("________________", { size: 22 })] })] }),
        new TableCell({ borders, width: { size: 1400, type: WidthType.DXA }, margins: { top: 60, bottom: 60, left: 80, right: 80 }, children: [new Paragraph({ children: [baseRun("__________", { size: 22 })] })] }),
        new TableCell({ borders, width: { size: 1200, type: WidthType.DXA }, margins: { top: 60, bottom: 60, left: 80, right: 80 }, children: [new Paragraph({ children: [baseRun("__________", { size: 22 })] })] }),
        new TableCell({ borders, width: { size: 1400, type: WidthType.DXA }, margins: { top: 60, bottom: 60, left: 80, right: 80 }, children: [new Paragraph({ children: [baseRun("¥__________", { size: 22 })] })] }),
        new TableCell({ borders, width: { size: 1400, type: WidthType.DXA }, margins: { top: 60, bottom: 60, left: 80, right: 80 }, children: [new Paragraph({ children: [baseRun("__________", { size: 22 })] })] }),
        new TableCell({ borders, width: { size: 2226, type: WidthType.DXA }, margins: { top: 60, bottom: 60, left: 80, right: 80 }, children: [new Paragraph({ children: [baseRun("________________", { size: 22 })] })] }),
      ]
    }));

    return new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      columnWidths: [600, 1800, 1400, 1200, 1400, 1400, 2226],
      rows: [headerRow, ...dataRows],
    });
  }

  const doc = new Document({
    styles: {
      default: { document: { run: { font: CJK_FONT, size: 24 } } },
    },
    sections: [{
      properties: {
        page: {
          size: { width: 11906, height: 16838 },
          margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
        }
      },
      children: [
        heading1("转租合同权利义务转让协议"),
        emptyLine(), emptyLine(),
        bodyPara("甲方（原出租方）：___________________________", { indent: false }),
        bodyPara("统一社会信用代码/身份证号：_________________", { indent: false }),
        bodyPara("联系地址：_________________________________", { indent: false }),
        bodyPara("联系人：______________    联系电话：________", { indent: false }),
        emptyLine(),
        bodyPara("乙方（原承租方/转租方）：___________________", { indent: false }),
        bodyPara("统一社会信用代码/身份证号：_________________", { indent: false }),
        bodyPara("联系地址：_________________________________", { indent: false }),
        bodyPara("联系人：______________    联系电话：________", { indent: false }),
        emptyLine(),
        bodyPara("丙方（次承租人）：_________________________", { indent: false }),
        bodyPara(`（如涉及多个次承租人，可另附清单作为本协议附件，本协议所称${LQ}丙方${RQ}包含全部次承租人）`, { indent: false, size: 22 }),
        bodyPara("统一社会信用代码/身份证号：_________________", { indent: false }),
        bodyPara("联系地址：_________________________________", { indent: false }),
        emptyLine(), emptyLine(),
        bodyPara("鉴于：", { indent: false, bold: true }),
        sectionNumber("1、", `甲乙双方于 ______年______月______日签订了《商铺租赁合同》（合同编号：______________，以下简称${LQ}主合同${RQ}），约定甲方将江西省抚州市东乡区子山路南侧、东乡区政府对面商铺（建筑面积 886.6 平方米）出租给乙方经营；`),
        sectionNumber("2、", "在主合同履行期间，乙方已将主合同项下部分承租商铺进行转租，分别与各次承租人签订了《商铺转租合同》（详见本协议附件一次承租人清单）；"),
        sectionNumber("3、", `现乙方因自身经营规划调整，依据主合同约定向甲方提出解除主合同；主合同第五条第4点明确约定：${LQ}如在合同期内由于乙方原因而造成本合同终止（不含转租），乙方所缴纳保证金不予退还，乙方分租商家由甲方接收${RQ}；`),
        sectionNumber("4、", "甲方同意按照主合同约定接收乙方已转租的全部商铺，丙方亦同意该等转租合同项下的权利义务由甲方概括承受。"),
        emptyLine(),
        bodyPara("经三方友好协商，依据《中华人民共和国民法典》第五百五十五条、第七百一十六条等相关规定，就转租合同权利义务转让事宜达成如下协议，以资共同遵守：", { indent: false }),
        emptyLine(),
        heading1("第一条   转让标的及范围"),
        bodyPara(`1.1 乙方将其与丙方（及附件一清单所列全部次承租人）分别签订的《商铺转租合同》（以下简称${LQ}转租合同${RQ}）项下的全部权利和义务，自本协议生效之日起概括转让给甲方。`),
        bodyPara("1.2 转让范围包括但不限于：出租商铺的交付义务、收取租金的权利、维护商铺的义务、承担转租合同项下违约责任的义务，以及因转租合同产生的全部债权债务。"),
        bodyPara("1.3 乙方已向丙方收取的全部押金、保证金（具体金额见附件一），由乙方在本协议生效后 ______ 日内全额转交给甲方，甲方收到后向丙方重新出具押金/保证金收据。"),
        emptyLine(),
        heading1("第二条   转让生效日期"),
        bodyPara("2.1 本协议自甲、乙、丙三方签字盖章之日起生效，转租合同的权利义务转让同时发生效力。"),
        bodyPara("2.2 自转让生效之日起，甲方即取代乙方成为转租合同项下的出租人，享有与承担转租合同中的全部权利和义务。"),
        emptyLine(),
        heading1("第三条   租金及相关费用的结算"),
        bodyPara("3.1 转让生效日前已到期的租金（如有欠缴），由丙方向乙方补付；转让生效日之后的租金，由丙方按照转租合同约定直接向甲方支付。"),
        bodyPara("3.2 转让生效日前丙方已预付但尚未发生的租金，乙方应在本协议生效后 ______ 日内退还给丙方，或经丙方同意直接转付甲方，作为丙方向甲方预付的租金。"),
        bodyPara("3.3 水电、物业、电梯电费等费用，按照实际使用情况结算至转让生效日。转让生效日前的费用由乙方承担（或按乙方与丙方的约定分担），之后的费用由丙方直接向甲方或相关方缴纳。"),
        emptyLine(),
        heading1("第四条   各方权利与义务"),
        bodyPara("4.1 甲方权利义务：", { indent: false, bold: true }),
        sectionNumber("（1）", "按照转租合同约定继续履行出租方义务，保障丙方正常经营使用商铺；"),
        sectionNumber("（2）", "直接向丙方收取转租合同约定的各项费用；"),
        sectionNumber("（3）", "行使原转租合同项下出租方的全部权利。"),
        emptyLine(),
        bodyPara("4.2 乙方权利义务：", { indent: false, bold: true }),
        sectionNumber("（1）", "协助甲方与丙方完成交接，包括但不限于转交转租合同原件、说明租赁期间未尽事宜等；"),
        sectionNumber("（2）", "按照本协议约定将已收取的押金、保证金及预收款转付甲方或退还丙方；"),
        sectionNumber("（3）", "配合丙方就转租合同转让事项办理必要的备案或告知手续；"),
        sectionNumber("（4）", "对转租合同转让生效前乙方在转租合同项下的违约行为（如有）承担相应责任。"),
        emptyLine(),
        bodyPara("4.3 丙方权利义务：", { indent: false, bold: true }),
        sectionNumber("（1）", "同意乙方将转租合同项下全部权利义务转让给甲方，并承诺继续按照转租合同约定履行义务；"),
        sectionNumber("（2）", "自转让生效日起，直接向甲方支付转租合同约定的各项费用；"),
        sectionNumber("（3）", "对转让生效前丙方在转租合同项下的违约行为（如有）承担相应责任。"),
        emptyLine(),
        heading1("第五条   与主合同解除的衔接"),
        bodyPara("5.1 本协议系乙方依据主合同约定解除与甲方主合同的配套安排，转租合同转让的完成与主合同的解除同时进行。"),
        bodyPara("5.2 转租合同全部权利义务转让完成且乙方办妥全部撤场手续后，甲、乙双方主合同项下的权利义务即告终结。乙方按照主合同第九条第7款约定支付三个月租金作为解除违约金。"),
        bodyPara("5.3 如因甲方原因未能按照本协议约定接收转租合同项下权利义务，乙方有权暂缓支付违约金，相关责任由甲方承担。"),
        emptyLine(),
        heading1("第六条   次承租人清单（附件一）"),
        emptyLine(),
        makeSubtenantTable(),
        emptyLine(),
        bodyPara("注：上表可按实际承租情况扩充或调整，最终以甲、乙双方确认并加盖公章的版本为准。", { indent: false, italics: true, size: 20 }),
        emptyLine(),
        heading1("第七条   违约责任"),
        bodyPara("7.1 任何一方违反本协议约定，给其他方造成损失的，应承担相应的赔偿责任。"),
        bodyPara("7.2 如乙方未按照本协议第三条约定及时转付押金、保证金或退还预收租金，每逾期一日应按应付金额的万分之五向丙方/甲方支付违约金。"),
        bodyPara("7.3 如甲方未按照本协议第四条约定履行出租方义务，影响丙方正常经营，丙方有权按照转租合同约定追究甲方违约责任。"),
        emptyLine(),
        heading1("第八条   争议解决"),
        bodyPara("本协议在履行过程中发生的争议，由三方协商解决；协商不成的，依法向商铺所在地（江西省抚州市东乡区）人民法院提起诉讼。"),
        emptyLine(),
        heading1("第九条   其他约定"),
        bodyPara("9.1 本协议自三方签字盖章之日起生效，一式叁份，甲、乙、丙三方各执壹份，具有同等法律效力。如丙方为多个，乙方应确保全部次承租人同意本协议条款并分别签字或盖章。"),
        bodyPara("9.2 本协议未尽事宜，三方可另行签订补充协议，补充协议与本协议具有同等法律效力。"),
        bodyPara("9.3 本协议附件为本协议不可分割的组成部分，与本协议正文具有同等法律效力。"),
        emptyLine(), emptyLine(),
        new Paragraph({ spacing: { before: 200 }, alignment: AlignmentType.CENTER, children: [baseRun("（以下无正文，为签署页）", { size: 22 })] }),
        emptyLine(), emptyLine(),
        signBlock("甲方（盖章）：____________________"),
        signLine("法定代表人/授权代表（签字）"),
        signBlock("日期：______年______月______日"),
        emptyLine(), emptyLine(),
        signBlock("乙方（盖章）：____________________"),
        signLine("法定代表人/授权代表（签字）"),
        signBlock("日期：______年______月______日"),
        emptyLine(), emptyLine(),
        signBlock("丙方/次承租人（盖章）：____________"),
        signLine("法定代表人/授权代表（签字）"),
        signBlock("日期：______年______月______日"),
        emptyLine(),
        new Paragraph({ spacing: { before: 60 }, children: [baseRun("（若有多个次承租人，可另附续页逐一签署）", { size: 20, italics: true })] }),
        emptyLine(), emptyLine(),
        new Paragraph({ spacing: { before: 160 }, children: [baseRun("【附件】", { size: 22, bold: true })] }),
        new Paragraph({ children: [baseRun("附件一：次承租人清单（见本协议第六条）", { size: 22 })] }),
        new Paragraph({ children: [baseRun("附件二：各转租合同原件/复印件", { size: 22 })] }),
        new Paragraph({ children: [baseRun("附件三：乙方与甲方原《商铺租赁合同》复印件", { size: 22 })] }),
      ]
    }]
  });
  return doc;
}

// ===================== 生成文件 =====================
async function main() {
  const noticeBuffer = await Packer.toBuffer(createTerminationNotice());
  const transferBuffer = await Packer.toBuffer(createTransferAgreement());

  fs.writeFileSync("/workspace/商铺租赁合同解除通知书.docx", noticeBuffer);
  fs.writeFileSync("/workspace/转租合同权利义务转让协议.docx", transferBuffer);

  console.log("OK - 两个文档已生成：");
  console.log("  1. /workspace/商铺租赁合同解除通知书.docx");
  console.log("  2. /workspace/转租合同权利义务转让协议.docx");
}

main().catch(err => { console.error("FAILED:", err); process.exit(1); });
