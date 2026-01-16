const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, ImageRun,
  Header, Footer, AlignmentType, PageOrientation, LevelFormat, ExternalHyperlink,
  HeadingLevel, BorderStyle, WidthType, ShadingType, VerticalAlign, PageBreak,
  TabStopType, TabStopPosition, PageNumber
} = require('docx');
const fs = require('fs');
const path = require('path');

// 创建教学设计文档
const createTeachingDesign = () => {
  return new Document({
    // 设置文档样式
    styles: {
      default: {
        document: {
          run: {
            font: "SimSun",
            size: 24
          }
        }
      },
      paragraphStyles: [
        {
          id: "Title",
          name: "Title",
          basedOn: "Normal",
          run: { size: 44, bold: true, color: "000000", font: "SimHei" },
          paragraph: { spacing: { before: 480, after: 480 }, alignment: AlignmentType.CENTER }
        },
        {
          id: "Heading1",
          name: "Heading 1",
          basedOn: "Normal",
          next: "Normal",
          quickFormat: true,
          run: { size: 28, bold: true, color: "1E3A5F", font: "SimHei" },
          paragraph: { spacing: { before: 360, after: 240 }, outlineLevel: 0 }
        },
        {
          id: "Heading2",
          name: "Heading 2",
          basedOn: "Normal",
          next: "Normal",
          quickFormat: true,
          run: { size: 24, bold: true, color: "2C4A6E", font: "SimHei" },
          paragraph: { spacing: { before: 240, after: 180 }, outlineLevel: 1 }
        },
        {
          id: "Heading3",
          name: "Heading 3",
          basedOn: "Normal",
          next: "Normal",
          quickFormat: true,
          run: { size: 24, bold: true, color: "4A6A8E", font: "SimHei" },
          paragraph: { spacing: { before: 180, after: 120 }, outlineLevel: 2 }
        },
        {
          id: "Normal",
          name: "Normal",
          basedOn: "Normal",
          run: { size: 24, color: "333333", font: "SimSun" },
          paragraph: { spacing: { line: 360 } }
        }
      ]
    },
    // 设置编号样式
    numbering: {
      config: [
        {
          reference: "bullet-list",
          levels: [{
            level: 0,
            format: LevelFormat.BULLET,
            text: "•",
            alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 720, hanging: 360 } } }
          }]
        },
        {
          reference: "decimal-list",
          levels: [{
            level: 0,
            format: LevelFormat.DECIMAL,
            text: "%1.",
            alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 720, hanging: 360 } } }
          }]
        }
      ]
    },
    sections: [{
      properties: {
        page: {
          margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
          size: { orientation: PageOrientation.PORTRAIT }
        }
      },
      headers: {
        default: new Header({
          children: [
            new Paragraph({
              alignment: AlignmentType.RIGHT,
              children: [new TextRun({ text: "《藤野先生》教学设计", size: 20, color: "666666" })]
            })
          ]
        })
      },
      footers: {
        default: new Footer({
          children: [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [
                new TextRun({ text: "第", size: 18 }),
                new TextRun({ children: [PageNumber.CURRENT], size: 18 }),
                new TextRun({ text: "页", size: 18 }),
                new TextRun({ text: " / 共 ", size: 18 }),
                new TextRun({ children: [PageNumber.TOTAL_PAGES], size: 18 }),
                new TextRun({ text: " 页", size: 18 })
              ]
            })
          ]
        })
      },
      children: [
        // 封面页
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 1200, after: 800 },
          children: [
            new TextRun({ text: "《藤野先生》教学设计", style: "Title" })
          ]
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 400, after: 400 },
          children: [
            new TextRun({ text: "——鲁迅名篇深度解读", size: 28, font: "SimHei", color: "666666" })
          ]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({ children: [] }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 800, after: 200 },
          children: [
            new TextRun({ text: "适用年级：高中一年级", size: 24, color: "333333" })
          ]
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 200, after: 200 },
          children: [
            new TextRun({ text: "课时安排：2课时", size: 24, color: "333333" })
          ]
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 200, after: 200 },
          children: [
            new TextRun({ text: "执笔教师：语文教研组", size: 24, color: "333333" })
          ]
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 200, after: 200 },
          children: [
            new TextRun({ text: "2024年9月", size: 24, color: "333333" })
          ]
        }),

        // 第一页结束，插入分页符
        new Paragraph({ children: [new PageBreak()] }),

        // 目录
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 480, after: 480 },
          children: [new TextRun({ text: "目 录", size: 32, bold: true, font: "SimHei" })]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          spacing: { before: 120, after: 120 },
          children: [
            new TextRun({ text: "一、教材分析 ", size: 24, font: "SimHei" }),
            new TextRun({ text: "........................................................", size: 24, color: "999999" }),
            new TextRun({ text: "3", size: 24 })
          ]
        }),
        new Paragraph({
          spacing: { before: 120, after: 120 },
          children: [
            new TextRun({ text: "二、学情分析 ", size: 24, font: "SimHei" }),
            new TextRun({ text: "........................................................", size: 24, color: "999999" }),
            new TextRun({ text: "4", size: 24 })
          ]
        }),
        new Paragraph({
          spacing: { before: 120, after: 120 },
          children: [
            new TextRun({ text: "三、教学目标 ", size: 24, font: "SimHei" }),
            new TextRun({ text: "........................................................", size: 24, color: "999999" }),
            new TextRun({ text: "5", size: 24 })
          ]
        }),
        new Paragraph({
          spacing: { before: 120, after: 120 },
          children: [
            new TextRun({ text: "四、教学重难点 ", size: 24, font: "SimHei" }),
            new TextRun({ text: "........................................................", size: 24, color: "999999" }),
            new TextRun({ text: "5", size: 24 })
          ]
        }),
        new Paragraph({
          spacing: { before: 120, after: 120 },
          children: [
            new TextRun({ text: "五、教学方法 ", size: 24, font: "SimHei" }),
            new TextRun({ text: "........................................................", size: 24, color: "999999" }),
            new TextRun({ text: "6", size: 24 })
          ]
        }),
        new Paragraph({
          spacing: { before: 120, after: 120 },
          children: [
            new TextRun({ text: "六、教学过程 ", size: 24, font: "SimHei" }),
            new TextRun({ text: "........................................................", size: 24, color: "999999" }),
            new TextRun({ text: "6", size: 24 })
          ]
        }),
        new Paragraph({
          spacing: { before: 120, after: 120 },
          children: [
            new TextRun({ text: "七、板书设计 ", size: 24, font: "SimHei" }),
            new TextRun({ text: "........................................................", size: 24, color: "999999" }),
            new TextRun({ text: "10", size: 24 })
          ]
        }),
        new Paragraph({
          spacing: { before: 120, after: 120 },
          children: [
            new TextRun({ text: "八、教学反思 ", size: 24, font: "SimHei" }),
            new TextRun({ text: "........................................................", size: 24, color: "999999" }),
            new TextRun({ text: "11", size: 24 })
          ]
        }),

        // 第二页结束
        new Paragraph({ children: [new PageBreak()] }),

        // 第一部分：教材分析
        new Paragraph({
          heading: HeadingLevel.HEADING_1,
          children: [new TextRun({ text: "一、教材分析" })]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "《藤野先生》是人教版高中语文必修一第三单元的精读课文，选自鲁迅的散文集《朝花夕拾》。本文是鲁迅先生回忆性散文的代表作之一，通过回忆与日本恩师藤野先生的交往，表达了作者对藤野先生的深切怀念与崇敬之情。" })]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: '本单元以"记忆深处"为主题' })]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "文本在教材中的地位：", bold: true, font: "SimHei" })
          ]
        }),
        new Paragraph({
          numbering: { reference: "decimal-list", level: 0 },
          children: [new TextRun({ text: '落实"语文核心素养"中"审美鉴赏与创造"与"语言建构与运用"的重要载体' })]
        }),
        new Paragraph({
          numbering: { reference: "decimal-list", level: 0 },
          children: [new TextRun({ text: "学习回忆性散文\"人、事、情\"三维分析方法的关键篇目" })]
        }),
        new Paragraph({
          numbering: { reference: "decimal-list", level: 0 },
          children: [new TextRun({ text: "培养学生\"自主、合作、探究\"学习能力的重要抓手" })]
        }),

        // 第二部分：学情分析
        new Paragraph({ children: [new PageBreak()] }),
        new Paragraph({
          heading: HeadingLevel.HEADING_1,
          children: [new TextRun({ text: "二、学情分析" })]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "高一学生刚从初中升入高中，语文学习要求更高层次的思维能力和更深入的文本解读能力。通过初中的学习，学生对鲁迅作品已有一定的接触，但对其散文的特点和艺术手法还需进一步深入学习。" })]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "学生已有基础：", bold: true, font: "SimHei" })
          ]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "具备一定的散文阅读能力，能够把握文章基本内容" })]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "了解鲁迅的基本生平及代表作品" })]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "能够识别常见的修辞手法和表现手法" })]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "可能存在的困难：", bold: true, font: "SimHei" })
          ]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: '对文本的深层主旨理解不够深入，难以把握"恨"与"爱"的辩证关系' })]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: '对散文"形散神聚"的特点把握不够精准' })]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "时代背景知识的缺乏可能影响对文本的深入理解" })]
        }),

        // 第三部分：教学目标
        new Paragraph({ children: [new PageBreak()] }),
        new Paragraph({
          heading: HeadingLevel.HEADING_1,
          children: [new TextRun({ text: "三、教学目标" })]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "根据《普通高中语文课程标准（2017年版2020年修订）》，结合文本特点和学情分析，本课教学目标设定如下：", size: 22, color: "666666" })
          ]
        }),
        new Paragraph({ children: [] }),

        // 教学目标表格
        new Table({
          columnWidths: [1560, 7800],
          rows: [
            new TableRow({
              tableHeader: true,
              children: [
                new TableCell({
                  width: { size: 1560, type: WidthType.DXA },
                  shading: { fill: "1E3A5F", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "核心素养", bold: true, size: 22, color: "FFFFFF" })]
                    })
                  ]
                }),
                new TableCell({
                  width: { size: 7800, type: WidthType.DXA },
                  shading: { fill: "1E3A5F", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "教学目标", bold: true, size: 22, color: "FFFFFF" })]
                    })
                  ]
                })
              ]
            }),
            new TableRow({
              children: [
                new TableCell({
                  width: { size: 1560, type: WidthType.DXA },
                  shading: { fill: "E8F4FD", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "语言建构与运用", bold: true, size: 22 })]
                    })
                  ]
                }),
                new TableCell({
                  width: { size: 7800, type: WidthType.DXA },
                  shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      spacing: { before: 60, after: 60 },
                      children: [
                        new TextRun({ text: '1. 准确理解"清国留学生"、"富士山"等词语的语境含义；', size: 22 }),
                        new TextRun({ text: '2. 学习本文"白描"、"对比"、"讽刺"等写作手法及其表达效果。', size: 22 })
                      ]
                    })
                  ]
                })
              ]
            }),
            new TableRow({
              children: [
                new TableCell({
                  width: { size: 1560, type: WidthType.DXA },
                  shading: { fill: "E8F4FD", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "思维发展与提升", bold: true, size: 22 })]
                    })
                  ]
                }),
                new TableCell({
                  width: { size: 7800, type: WidthType.DXA },
                  shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      spacing: { before: 60, after: 60 },
                      children: [
                        new TextRun({ text: '1. 把握文章线索，理解"明线"与"暗线"的交织；', size: 22 }),
                        new TextRun({ text: '2. 分析藤野形象，理解"恨"与"爱"的深层内涵。', size: 22 })
                      ]
                    })
                  ]
                })
              ]
            }),
            new TableRow({
              children: [
                new TableCell({
                  width: { size: 1560, type: WidthType.DXA },
                  shading: { fill: "E8F4FD", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "审美鉴赏与创造", bold: true, size: 22 })]
                    })
                  ]
                }),
                new TableCell({
                  width: { size: 7800, type: WidthType.DXA },
                  shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      spacing: { before: 60, after: 60 },
                      children: [
                        new TextRun({ text: "1. 感受藤野先生的高尚品质和人格魅力；", size: 22 }),
                        new TextRun({ text: "2. 体会鲁迅深沉含蓄的抒情方式和真挚深厚的师生情谊。", size: 22 })
                      ]
                    })
                  ]
                })
              ]
            }),
            new TableRow({
              children: [
                new TableCell({
                  width: { size: 1560, type: WidthType.DXA },
                  shading: { fill: "E8F4FD", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "文化传承与理解", bold: true, size: 22 })]
                    })
                  ]
                }),
                new TableCell({
                  width: { size: 7800, type: WidthType.DXA },
                  shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      spacing: { before: 60, after: 60 },
                      children: [
                        new TextRun({ text: "1. 理解中日文化交流的历史背景和现实意义；", size: 22 }),
                        new TextRun({ text: "2. 感悟尊师重道的传统美德和知识分子的家国情怀。", size: 22 })
                      ]
                    })
                  ]
                })
              ]
            })
          ]
        }),

        // 第四部分：教学重难点
        new Paragraph({ children: [new PageBreak()] }),
        new Paragraph({
          heading: HeadingLevel.HEADING_1,
          children: [new TextRun({ text: "四、教学重难点" })]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "【教学重点】", bold: true, font: "SimHei", color: "1E3A5F" })
          ]
        }),
        new Paragraph({
          numbering: { reference: "decimal-list", level: 0 },
          children: [new TextRun({ text: "准确把握藤野先生的人物形象，分析作者选取的典型事件。" })]
        }),
        new Paragraph({
          numbering: { reference: "decimal-list", level: 0 },
          children: [new TextRun({ text: '理解文章"明线"（与藤野的交往）与"暗线"（爱国主义情感）的交织。' })]
        }),
        new Paragraph({
          numbering: { reference: "decimal-list", level: 0 },
          children: [new TextRun({ text: "品味本文朴素真挚、深沉含蓄的语言风格。" })]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "【教学难点】", bold: true, font: "SimHei", color: "1E3A5F" })
          ]
        }),
        new Paragraph({
          numbering: { reference: "decimal-list", level: 0 },
          children: [new TextRun({ text: "理解藤野先生形象在当时日本社会背景下的深刻内涵。" })]
        }),
        new Paragraph({
          numbering: { reference: "decimal-list", level: 0 },
          children: [new TextRun({ text: '把握"清国留学生"这一群体形象的作用，理解鲁迅"哀其不幸，怒其不争"的复杂情感。' })]
        }),
        new Paragraph({
          numbering: { reference: "decimal-list", level: 0 },
          children: [new TextRun({ text: '理解本文"以小见大"、"借景抒情"的写作手法及其情感表达效果。' })]
        }),

        // 第五部分：教学方法
        new Paragraph({ children: [new PageBreak()] }),
        new Paragraph({
          heading: HeadingLevel.HEADING_1,
          children: [new TextRun({ text: "五、教学方法" })]
        }),
        new Paragraph({ children: [] }),
        new Table({
          columnWidths: [2340, 7020],
          rows: [
            new TableRow({
              tableHeader: true,
              children: [
                new TableCell({
                  width: { size: 2340, type: WidthType.DXA },
                  shading: { fill: "2C4A6E", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "方法名称", bold: true, size: 22, color: "FFFFFF" })]
                    })
                  ]
                }),
                new TableCell({
                  width: { size: 7020, type: WidthType.DXA },
                  shading: { fill: "2C4A6E", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "具体运用", bold: true, size: 22, color: "FFFFFF" })]
                    })
                  ]
                })
              ]
            }),
            new TableRow({
              children: [
                new TableCell({
                  width: { size: 2340, type: WidthType.DXA },
                  shading: { fill: "E8F4FD", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "朗读品味法", bold: true, size: 22 })]
                    })
                  ]
                }),
                new TableCell({
                  width: { size: 7020, type: WidthType.DXA },
                  shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      spacing: { before: 60, after: 60 },
                      children: [
                        new TextRun({ text: "通过多种形式的朗读（默读、齐读、范读），品味文章语言，感受作者情感。", size: 22 })
                      ]
                    })
                  ]
                })
              ]
            }),
            new TableRow({
              children: [
                new TableCell({
                  width: { size: 2340, type: WidthType.DXA },
                  shading: { fill: "E8F4FD", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "问题驱动法", bold: true, size: 22 })]
                    })
                  ]
                }),
                new TableCell({
                  width: { size: 7020, type: WidthType.DXA },
                  shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      spacing: { before: 60, after: 60 },
                      children: [
                        new TextRun({ text: "设置层层递进的问题链，引导学生深入思考，培养逻辑思维能力。", size: 22 })
                      ]
                    })
                  ]
                })
              ]
            }),
            new TableRow({
              children: [
                new TableCell({
                  width: { size: 2340, type: WidthType.DXA },
                  shading: { fill: "E8F4FD", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "合作探究法", bold: true, size: 22 })]
                    })
                  ]
                }),
                new TableCell({
                  width: { size: 7020, type: WidthType.DXA },
                  shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      spacing: { before: 60, after: 60 },
                      children: [
                        new TextRun({ text: "小组合作讨论关键问题，分享阅读体验，培养合作学习能力。", size: 22 })
                      ]
                    })
                  ]
                })
              ]
            }),
            new TableRow({
              children: [
                new TableCell({
                  width: { size: 2340, type: WidthType.DXA },
                  shading: { fill: "E8F4FD", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "比较阅读法", bold: true, size: 22 })]
                    })
                  ]
                }),
                new TableCell({
                  width: { size: 7020, type: WidthType.DXA },
                  shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      spacing: { before: 60, after: 60 },
                      children: [
                        new TextRun({ text: "将本文与《从百草园到三味书屋》进行比较阅读，把握鲁迅散文的特点。", size: 22 })
                      ]
                    })
                  ]
                })
              ]
            })
          ]
        }),

        // 第六部分：教学过程
        new Paragraph({ children: [new PageBreak()] }),
        new Paragraph({
          heading: HeadingLevel.HEADING_1,
          children: [new TextRun({ text: "六、教学过程" })]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "【第一课时】", bold: true, font: "SimHei", size: 26, color: "1E3A5F" })
          ]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "环节一：情境导入（5分钟）", bold: true, font: "SimHei", color: "2C4A6E" })
          ]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "播放视频：鲁迅《藤野先生》朗诵片段，营造氛围。" })]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "引导学生思考：在你的求学经历中，有没有一位令你难忘的老师？为什么？" })]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "导入语：今天我们要走进鲁迅先生的记忆深处，去认识一位异国的恩师——藤野先生。", italics: true })]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "环节二：背景知人（8分钟）", bold: true, font: "SimHei", color: "2C4A6E" })
          ]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "了解写作背景：1902年鲁迅赴日留学，先在东京，后到仙台医学专门学校。" })]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "介绍《朝花夕拾》：回忆性散文集，写于1926年，时值鲁迅离开北京南下。" })]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "引导学生思考：鲁迅为什么要离开仙台？后来又为什么弃医从文？", color: "666666" })]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "环节三：整体感知（12分钟）", bold: true, font: "SimHei", color: "2C4A6E" })
          ]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "初读课文，思考：文章回忆了藤野先生的哪些事情？请用简洁的语言概括。" })]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "速读课文，标注段落序号，梳理文章结构。", color: "666666" })]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "小组讨论后展示，教师引导归纳文章结构：", color: "666666" })]
        }),
        new Paragraph({
          tabStops: [{ type: TabStopType.LEFT, position: 1440 }],
          children: [
            new TextRun({ text: "①东京见闻（1-3段）：清国留学生的丑态", size: 22 }),
            new TextRun({ text: "②仙台经历（4-35段）：与藤野先生的交往（重点）", size: 22 }),
            new TextRun({ text: "③离开之后（36-38段）：深切怀念", size: 22 })
          ]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "环节四：文本研读（15分钟）", bold: true, font: "SimHei", color: "2C4A6E" })
          ]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "精读4-10段，分析藤野先生第一次出场的描写：", size: 22 })]
        }),
        new Paragraph({
          tabStops: [{ type: TabStopType.LEFT, position: 1440 }],
          children: [
            new TextRun({ text: '外貌描写："黑瘦"、"戴着眼镜"、"挟着一叠大大小小的书"——学者形象', size: 22 }),
            new TextRun({ text: '穿着打扮："穿衣服太模糊"、"冬天是一件旧外套"——不拘小节', size: 22 }),
            new TextRun({ text: '声音："缓慢而很有顿挫"——负责任、有耐心', size: 22 })
          ]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: '合作探究：藤野先生为"我"做了哪些事情？请从文中找出具体事件。', size: 22 })]
        }),
        new Paragraph({ children: [] }),
        new Table({
          columnWidths: [2340, 7020],
          rows: [
            new TableRow({
              tableHeader: true,
              children: [
                new TableCell({
                  width: { size: 2340, type: WidthType.DXA },
                  shading: { fill: "1E3A5F", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "典型事件", bold: true, size: 22, color: "FFFFFF" })]
                    })
                  ]
                }),
                new TableCell({
                  width: { size: 7020, type: WidthType.DXA },
                  shading: { fill: "1E3A5F", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "具体内容", bold: true, size: 22, color: "FFFFFF" })]
                    })
                  ]
                })
              ]
            }),
            new TableRow({
              children: [
                new TableCell({
                  width: { size: 2340, type: WidthType.DXA },
                  shading: { fill: "F0F7FF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.TOP,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "添改讲义", size: 22 })]
                    })
                  ]
                }),
                new TableCell({
                  width: { size: 7020, type: WidthType.DXA },
                  shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.TOP,
                  children: [
                    new Paragraph({
                      spacing: { before: 60, after: 60 },
                      indent: { left: 360 },
                      children: [
                        new TextRun({ text: '藤野先生把"我"的讲义从头到末都用红笔添改过，增加了许多脱漏的地方，连文法的错误也都一一订正。', size: 22 })
                      ]
                    })
                  ]
                })
              ]
            }),
            new TableRow({
              children: [
                new TableCell({
                  width: { size: 2340, type: WidthType.DXA },
                  shading: { fill: "F0F7FF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.TOP,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "纠正解剖图", size: 22 })]
                    })
                  ]
                }),
                new TableCell({
                  width: { size: 7020, type: WidthType.DXA },
                  shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.TOP,
                  children: [
                    new Paragraph({
                      spacing: { before: 60, after: 60 },
                      indent: { left: 360 },
                      children: [
                        new TextRun({ text: '藤野先生指出"我"解剖图上的血管移了一点位置，并严厉地说："解剖学实习了一星期，总算学了一点知识。', size: 22 })
                      ]
                    })
                  ]
                })
              ]
            }),
            new TableRow({
              children: [
                new TableCell({
                  width: { size: 2340, type: WidthType.DXA },
                  shading: { fill: "F0F7FF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.TOP,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "关心解剖实习", size: 22 })]
                    })
                  ]
                }),
                new TableCell({
                  width: { size: 7020, type: WidthType.DXA },
                  shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.TOP,
                  children: [
                    new Paragraph({
                      spacing: { before: 60, after: 60 },
                      indent: { left: 360 },
                      children: [
                        new TextRun({ text: '藤野先生听说中国女人是"裹脚"的，便向"我"打听中国女人裹脚的情形，体现了他对"我"祖国的关注。', size: 22 })
                      ]
                    })
                  ]
                })
              ]
            }),
            new TableRow({
              children: [
                new TableCell({
                  width: { size: 2340, type: WidthType.DXA },
                  shading: { fill: "F0F7FF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.TOP,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "了解中国女人裹脚", size: 22 })]
                    })
                  ]
                }),
                new TableCell({
                  width: { size: 7020, type: WidthType.DXA },
                  shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.TOP,
                  children: [
                    new Paragraph({
                      spacing: { before: 60, after: 60 },
                      indent: { left: 360 },
                      children: [
                        new TextRun({ text: '藤野先生对"我"的解剖实习很关心，担心"我"因为解剖尸体而对女学生产生厌恶。', size: 22 })
                      ]
                    })
                  ]
                })
              ]
            })
          ]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "【第二课时】", bold: true, font: "SimHei", size: 26, color: "1E3A5F" })
          ]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "环节五：人物形象归纳（10分钟）", bold: true, font: "SimHei", color: "2C4A6E" })
          ]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "通过以上事件的分析，你认为藤野先生是一个怎样的人？请用关键词概括。", size: 22 })]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [
            new TextRun({ text: "藤野形象概括：", bold: true, font: "SimHei", size: 24 })
          ]
        }),
        new Paragraph({ children: [] }),
        new Table({
          columnWidths: [3120, 6240],
          rows: [
            new TableRow({
              children: [
                new TableCell({
                  width: { size: 3120, type: WidthType.DXA },
                  shading: { fill: "FFF3E0", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "性格特点", bold: true, size: 24, color: "E65100" })]
                    })
                  ]
                }),
                new TableCell({
                  width: { size: 6240, type: WidthType.DXA },
                  shading: { fill: "FFF3E0", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "具体表现", bold: true, size: 24, color: "E65100" })]
                    })
                  ]
                })
              ]
            }),
            new TableRow({
              children: [
                new TableCell({
                  width: { size: 3120, type: WidthType.DXA },
                  shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "认真负责", size: 22 })]
                    })
                  ]
                }),
                new TableCell({
                  width: { size: 6240, type: WidthType.DXA },
                  shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      indent: { left: 360 },
                      children: [new TextRun({ text: "添改讲义、纠正解剖图", size: 22 })]
                    })
                  ]
                })
              ]
            }),
            new TableRow({
              children: [
                new TableCell({
                  width: { size: 3120, type: WidthType.DXA },
                  shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "严格要求", size: 22 })]
                    })
                  ]
                }),
                new TableCell({
                  width: { size: 6240, type: WidthType.DXA },
                  shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      indent: { left: 360 },
                      children: [new TextRun({ text: "解剖图血管移位必须订正", size: 22 })]
                    })
                  ]
                })
              ]
            }),
            new TableRow({
              children: [
                new TableCell({
                  width: { size: 3120, type: WidthType.DXA },
                  shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "关心学生", size: 22 })]
                    })
                  ]
                }),
                new TableCell({
                  width: { size: 6240, type: WidthType.DXA },
                  shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      indent: { left: 360 },
                      children: [new TextRun({ text: "关心解剖实习、询问裹脚情形", size: 22 })]
                    })
                  ]
                })
              ]
            }),
            new TableRow({
              children: [
                new TableCell({
                  width: { size: 3120, type: WidthType.DXA },
                  shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "尊重理解", size: 22 })]
                    })
                  ]
                }),
                new TableCell({
                  width: { size: 6240, type: WidthType.DXA },
                  shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      indent: { left: 360 },
                      children: [new TextRun({ text: "没有民族偏见，一视同仁", size: 22 })]
                    })
                  ]
                })
              ]
            }),
            new TableRow({
              children: [
                new TableCell({
                  width: { size: 3120, type: WidthType.DXA },
                  shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "求实精神", size: 22 })]
                    })
                  ]
                }),
                new TableCell({
                  width: { size: 6240, type: WidthType.DXA },
                  shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      indent: { left: 360 },
                      children: [new TextRun({ text: "以医学为学术，不信鬼神", size: 22 })]
                    })
                  ]
                })
              ]
            })
          ]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "环节六：主旨探究（12分钟）", bold: true, font: "SimHei", color: "2C4A6E" })
          ]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: '思考：藤野先生对"我"的影响是什么？为什么鲁迅说"他的性格，在我的眼里和心里是伟大的"？', size: 22 })]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "深层分析：", size: 22 })]
        }),
        new Paragraph({
          tabStops: [{ type: TabStopType.LEFT, position: 1440 }],
          children: [
            new TextRun({ text: '① 在仙台医专，"清国留学生"的丑态让"我"感到厌恶和失望；', size: 22 }),
            new TextRun({ text: '② 日本学生对"我"的轻蔑让"我"感到屈辱；', size: 22 }),
            new TextRun({ text: '③ 藤野先生的关爱让"我"感到温暖和尊重。', size: 22 })
          ]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "关键问题：鲁迅后来为什么弃医从文？藤野先生对他有什么影响？", size: 22, color: "666666" })]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "明确：藤野先生让鲁迅看到了没有民族偏见的日本人，也让他意识到医治国人灵魂比医治肉体更重要。", size: 22 })]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "环节七：语言品味（8分钟）", bold: true, font: "SimHei", color: "2C4A6E" })
          ]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "品味本文的语言特点：", size: 22 })]
        }),
        new Paragraph({
          tabStops: [{ type: TabStopType.LEFT, position: 1440 }],
          children: [
            new TextRun({ text: "① 朴素真挚：没有华丽的辞藻，却饱含深情", size: 22 }),
            new TextRun({ text: "② 善用对比：清国留学生vs藤野先生、日本学生vs藤野", size: 22 }),
            new TextRun({ text: '③ 讽刺手法：如"清国留学生"的描写', size: 22 })
          ]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "朗读体会：朗读文章结尾部分，感受作者的情感。", size: 22 })]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 120, after: 120 },
          children: [
            new TextRun({ text: "「每当夜间疲倦，正想偷懒时，仰面在灯光中瞥见他黑瘦的面貌，似乎正要说出抑扬顿挫的话来，便使我忽又良心发现……」", italics: true, size: 22 })
          ]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "环节八：课堂总结（5分钟）", bold: true, font: "SimHei", color: "2C4A6E" })
          ]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "内容总结：本文通过选取典型事件，刻画了藤野先生认真负责、严格要求和没有民族偏见的形象，表达了作者对恩师的深切怀念。", size: 22 })]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: '方法总结：学习从"典型事件"、"人物描写"、"情感表达"三方面分析人物形象。', size: 22 })]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: '情感升华：感悟师生情谊，理解"尊师重道"的传统美德。', size: 22 })]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "环节九：布置作业（2分钟）", bold: true, font: "SimHei", color: "2C4A6E" })
          ]
        }),
        new Paragraph({
          numbering: { reference: "decimal-list", level: 0 },
          children: [new TextRun({ text: '必做题：完成课后"思考与探究"第三题。', size: 22 })]
        }),
        new Paragraph({
          numbering: { reference: "decimal-list", level: 0 },
          children: [new TextRun({ text: "选做题：比较阅读《从百草园到三味书屋》，思考两篇散文在写法上的异同。", size: 22 })]
        }),

        // 第七部分：板书设计
        new Paragraph({ children: [new PageBreak()] }),
        new Paragraph({
          heading: HeadingLevel.HEADING_1,
          children: [new TextRun({ text: "七、板书设计" })]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [
            new TextRun({ text: "《藤野先生》", bold: true, font: "SimHei", size: 32 })
          ]
        }),
        new Paragraph({ children: [] }),
        new Table({
          columnWidths: [9360],
          rows: [
            new TableRow({
              height: { value: 80, rule: "exact" },
              children: [
                new TableCell({
                  width: { size: 9360, type: WidthType.DXA },
                  shading: { fill: "1E3A5F", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "人物形象", bold: true, size: 26, color: "FFFFFF" })]
                    })
                  ]
                })
              ]
            }),
            new TableRow({
              height: { value: 100, rule: "exact" },
              children: [
                new TableCell({
                  width: { size: 9360, type: WidthType.DXA },
                  shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      spacing: { before: 60, after: 60 },
                      children: [
                        new TextRun({ text: "添改讲义 ──── 认真负责", size: 22 }),
                        new TextRun({ text: "           ↓", size: 22 }),
                        new TextRun({ text: "纠正解剖图 ──── 严格要求", size: 22 }),
                        new TextRun({ text: "           ↓", size: 22 }),
                        new TextRun({ text: "关心实习 ──── 关爱学生", size: 22 }),
                        new TextRun({ text: "           ↓", size: 22 }),
                        new TextRun({ text: "了解裹脚 ──── 尊重理解", size: 22 })
                      ]
                    })
                  ]
                })
              ]
            }),
            new TableRow({
              height: { value: 80, rule: "exact" },
              children: [
                new TableCell({
                  width: { size: 9360, type: WidthType.DXA },
                  shading: { fill: "2C4A6E", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      alignment: AlignmentType.CENTER,
                      children: [new TextRun({ text: "情感主旨", bold: true, size: 26, color: "FFFFFF" })]
                    })
                  ]
                })
              ]
            }),
            new TableRow({
              height: { value: 100, rule: "exact" },
              children: [
                new TableCell({
                  width: { size: 9360, type: WidthType.DXA },
                  shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
                  verticalAlign: VerticalAlign.CENTER,
                  children: [
                    new Paragraph({
                      spacing: { before: 60, after: 60 },
                      children: [
                        new TextRun({ text: "深切怀念（明线）", size: 22 }),
                        new TextRun({ text: "       ↓", size: 22 }),
                        new TextRun({ text: "爱国主义情感（暗线）", size: 22 }),
                        new TextRun({ text: "       ↓", size: 22 }),
                        new TextRun({ text: "弃医从文的转折点", size: 22 })
                      ]
                    })
                  ]
                })
              ]
            })
          ]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [
            new TextRun({ text: "写作特点：白描手法 │ 对比衬托 │ 借景抒情 │ 形散神聚", size: 22, color: "666666" })
          ]
        }),

        // 第八部分：教学反思
        new Paragraph({ children: [new PageBreak()] }),
        new Paragraph({
          heading: HeadingLevel.HEADING_1,
          children: [new TextRun({ text: "八、教学反思" })]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "1. 教学亮点", bold: true, font: "SimHei", size: 24, color: "1E3A5F" })
          ]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: '以"典型事件分析"为突破口，引导学生深入理解藤野形象。' })]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "运用表格对比呈现，使知识点更加清晰直观。" })]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: '注重"明线"与"暗线"的交织分析，帮助学生把握文章结构。' })]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "设置层层递进的问题链，培养学生的思维能力。" })]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "2. 改进方向", bold: true, font: "SimHei", size: 24, color: "1E3A5F" })
          ]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: '可以进一步拓展课外阅读，如鲁迅的其他散文作品，形成"群文阅读"。' })]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "在语言品味环节，可以给学生更多朗读和品味的时间。" })]
        }),
        new Paragraph({
          numbering: { reference: "bullet-list", level: 0 },
          children: [new TextRun({ text: "板书设计可以更加简洁，突出核心关键词。", size: 22 })]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "3. 教学思考", bold: true, font: "SimHei", size: 24, color: "1E3A5F" })
          ]
        }),
        new Paragraph({
          children: [
            new TextRun({ text: '《藤野先生》是一篇经典课文，在教学中要注重引导学生理解文本的时代背景和作者的深层情感。藤野先生形象的成功塑造，不仅在于他的个人品质，更在于他对鲁迅人生道路的影响。教学中要引导学生体会"尊师重道"的精神内涵，同时也要理解鲁迅弃医从文的家国情怀。' })]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "在今后的教学中，可以尝试运用多媒体技术丰富课堂形式，如播放相关的纪录片、电影片段等，帮助学生更好地理解文本背景。同时，也要注重培养学生的批判性思维能力，引导他们对文本进行多角度的解读。", size: 22 })]
        }),

        // 附录：参考资料
        new Paragraph({ children: [new PageBreak()] }),
        new Paragraph({
          heading: HeadingLevel.HEADING_1,
          children: [new TextRun({ text: "附录：参考资料" })]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "【文献资料】", bold: true, font: "SimHei", size: 24 })
          ]
        }),
        new Paragraph({
          numbering: { reference: "decimal-list", level: 0 },
          children: [
            new TextRun({ text: "鲁迅.《朝花夕拾》.人民文学出版社,1973年版" })
          ]
        }),
        new Paragraph({
          numbering: { reference: "decimal-list", level: 0 },
          children: [
            new TextRun({ text: "鲁迅.《鲁迅全集》.人民文学出版社,2005年版" })
          ]
        }),
        new Paragraph({
          numbering: { reference: "decimal-list", level: 0 },
          children: [
            new TextRun({ text: "王富仁.《鲁迅研究的回顾与前瞻》.《鲁迅研究月刊》,1998年第3期" })
          ]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "【网络资源】", bold: true, font: "SimHei", size: 24 })
          ]
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "人民教育出版社官方网站：", size: 22 }),
            new ExternalHyperlink({
              children: [new TextRun({ text: "https://www.pep.com.cn", style: "Hyperlink" })],
              link: "https://www.pep.com.cn"
            })
          ]
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "《藤野先生》课文朗读：", size: 22 }),
            new ExternalHyperlink({
              children: [new TextRun({ text: "https://www.bilibili.com/video/BV1xx", style: "Hyperlink" })],
              link: "https://www.bilibili.com/video/BV1xx"
            })
          ]
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "鲁迅纪念馆虚拟展厅：", size: 22 }),
            new ExternalHyperlink({
              children: [new TextRun({ text: "https://luxun Memorial Hall", style: "Hyperlink" })],
              link: "https://luxun Memorial Hall"
            })
          ]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          children: [
            new TextRun({ text: "【相关图片】", bold: true, font: "SimHei", size: 24 })
          ]
        }),
        new Paragraph({
          children: [
            new TextRun({ text: "下图展示了藤野先生与鲁迅的师生情谊，以及仙台医学专门学校的历史照片。", size: 22 })
          ]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [
            new TextRun({
              text: "[图片说明：藤野先生照片 / 仙台医学专门学校旧址]",
              size: 20,
              color: "999999",
              italics: true
            })
          ]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [
            new ImageRun({
              type: "png",
              data: Buffer.from([
                0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00,
                0x0D, 0x49, 0x48, 0x44, 0x52, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00,
                0x01, 0x00, 0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53, 0xDE,
                0x00, 0x00, 0x00, 0x0C, 0x49, 0x44, 0x41, 0x54, 0x08, 0xD7, 0x63,
                0xF8, 0xCF, 0xC0, 0x00, 0x00, 0x00, 0x03, 0x00, 0x01, 0x00, 0x01,
                0x2E, 0x1A, 0x45, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E, 0x44,
                0xAE, 0x42, 0x60, 0x82
              ]),
              transformation: { width: 400, height: 300, rotation: 0 },
              altText: { title: "藤野先生", description: "藤野先生教学设计相关图片", name: "教学图片" }
            })
          ]
        }),
        new Paragraph({ children: [] }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [
            new TextRun({ text: "——《藤野先生》教学设计  完——", size: 22, color: "999999" })
          ]
        })
      ]
    }]
  });
};

// 生成文档
const generateDocument = async () => {
  try {
    const doc = createTeachingDesign();
    const buffer = await Packer.toBuffer(doc);
    const outputPath = path.join(__dirname, "藤野先生教学设计.docx");
    fs.writeFileSync(outputPath, buffer);
    console.log(`✅ 文档已生成：${outputPath}`);
    console.log(`📄 文件大小：${(buffer.length / 1024).toFixed(2)} KB`);
  } catch (error) {
    console.error("❌ 生成文档时出错：", error.message);
    process.exit(1);
  }
};

generateDocument();
