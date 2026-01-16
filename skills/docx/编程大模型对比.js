const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, 
        AlignmentType, BorderStyle, WidthType, ShadingType, VerticalAlign, 
        HeadingLevel, LevelFormat, PageBreak } = require('docx');
const fs = require('fs');

async function generateModelComparisonDocx() {
    const doc = new Document({
        styles: {
            default: {
                document: {
                    run: { font: "Arial", size: 22 }
                }
            },
            paragraphStyles: [
                {
                    id: "Title",
                    name: "Title",
                    basedOn: "Normal",
                    run: { size: 44, bold: true, color: "1E3A5F", font: "Arial" },
                    paragraph: { spacing: { before: 400, after: 400 }, alignment: AlignmentType.CENTER }
                },
                {
                    id: "Heading1",
                    name: "Heading 1",
                    basedOn: "Normal",
                    next: "Normal",
                    quickFormat: true,
                    run: { size: 28, bold: true, color: "2E5090", font: "Arial" },
                    paragraph: { spacing: { before: 320, after: 200 }, outlineLevel: 0 }
                },
                {
                    id: "Heading2",
                    name: "Heading 2",
                    basedOn: "Normal",
                    next: "Normal",
                    quickFormat: true,
                    run: { size: 24, bold: true, color: "3D6B99", font: "Arial" },
                    paragraph: { spacing: { before: 240, after: 160 }, outlineLevel: 1 }
                },
                {
                    id: "Heading3",
                    name: "Heading 3",
                    basedOn: "Normal",
                    next: "Normal",
                    quickFormat: true,
                    run: { size: 22, bold: true, color: "4A7AB0", font: "Arial" },
                    paragraph: { spacing: { before: 180, after: 120 }, outlineLevel: 2 }
                },
                {
                    id: "MyQuote",
                    name: "My Quote",
                    basedOn: "Normal",
                    run: { size: 20, italics: true, color: "666666" },
                    paragraph: { indent: { left: 720 }, spacing: { after: 120 } }
                },
                {
                    id: "HighlightText",
                    name: "Highlight Text",
                    basedOn: "Normal",
                    run: { bold: true, color: "CC2929", size: 22 }
                }
            ]
        },
        numbering: {
            config: [
                {
                    reference: "features-bullets",
                    levels: [{
                        level: 0,
                        format: LevelFormat.BULLET,
                        text: "•",
                        alignment: AlignmentType.LEFT,
                        style: { paragraph: { indent: { left: 720, hanging: 360 } } }
                    }]
                },
                {
                    reference: "steps-numbered",
                    levels: [{
                        level: 0,
                        format: LevelFormat.DECIMAL,
                        text: "%1.",
                        alignment: AlignmentType.LEFT,
                        style: { paragraph: { indent: { left: 720, hanging: 360 } } }
                    }]
                },
                {
                    reference: "pros-list",
                    levels: [{
                        level: 0,
                        format: LevelFormat.DECIMAL,
                        text: "%1.",
                        alignment: AlignmentType.LEFT,
                        style: { paragraph: { indent: { left: 720, hanging: 360 } } }
                    }]
                },
                {
                    reference: "cons-list",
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
                    margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
                }
            },
            children: [
                // 文档标题
                new Paragraph({
                    heading: HeadingLevel.TITLE,
                    children: [new TextRun("多款编程大模型对比")]
                }),
                
                new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { after: 240 },
                    children: [new TextRun({ text: "主流 AI 编程助手综合评测", size: 24, color: "666666" })]
                }),

                // 简介段落
                new Paragraph({
                    children: [new TextRun({ text: "随着人工智能技术的快速发展，AI 编程助手已经成为开发者提升效率的重要工具。本文将对市场上主流的编程大模型进行全面的对比分析，帮助开发者选择最适合自己需求的工具。", size: 22 })]
                }),

                new Paragraph({ children: [new TextRun({ text: "" })] }),

                // 第一章：概述
                new Paragraph({
                    heading: HeadingLevel.HEADING_1,
                    children: [new TextRun("一、概述")]
                }),

                new Paragraph({
                    children: [new TextRun({ text: "目前市场上主流的 AI 编程助手包括：", size: 22 })]
                }),

                // 工具列表
                new Paragraph({
                    numbering: { reference: "steps-numbered", level: 0 },
                    children: [new TextRun({ text: "GitHub Copilot - 由 GitHub 和 OpenAI 联合开发的 AI 代码助手" })]
                }),
                new Paragraph({
                    numbering: { reference: "steps-numbered", level: 0 },
                    children: [new TextRun({ text: "Claude Code - Anthropic 推出的专业编程助手" })]
                }),
                new Paragraph({
                    numbering: { reference: "steps-numbered", level: 0 },
                    children: [new TextRun({ text: "Cursor - 专注于 AI 辅助编程的现代代码编辑器" })]
                }),
                new Paragraph({
                    numbering: { reference: "steps-numbered", level: 0 },
                    children: [new TextRun({ text: "ChatGPT - OpenAI 的大型语言模型，可辅助编程" })]
                }),
                new Paragraph({
                    numbering: { reference: "steps-numbered", level: 0 },
                    children: [new TextRun({ text: "Tabnine - 老牌 AI 代码补全工具" })]
                }),
                new Paragraph({
                    numbering: { reference: "steps-numbered", level: 0 },
                    children: [new TextRun({ text: "Codeium - 免费开源的 AI 编程助手" })]
                }),

                new Paragraph({ children: [new TextRun({ text: "" })] }),

                // 第二章：功能对比表
                new Paragraph({
                    heading: HeadingLevel.HEADING_1,
                    children: [new TextRun("二、功能对比")]
                }),

                new Paragraph({
                    children: [new TextRun({ text: "下表详细列出了各款编程大模型的核心功能对比：", size: 22 })]
                }),

                // 对比表格
                createComparisonTable(),

                new Paragraph({ children: [new TextRun({ text: "" })] }),

                // 第三章：详细分析
                new Paragraph({
                    heading: HeadingLevel.HEADING_1,
                    children: [new TextRun("三、详细分析")]
                }),

                new Paragraph({ children: [new TextRun({ text: "" })] }),

                // 各模型优缺点
                new Paragraph({
                    heading: HeadingLevel.HEADING_2,
                    children: [new TextRun("3.1 GitHub Copilot")]
                }),

                new Paragraph({
                    style: "MyQuote",
                    children: [new TextRun({ text: "GitHub Copilot 是市场上最早推出的 AI 编程助手，依托 GitHub 庞大的代码库进行训练。", size: 20 })]
                }),

                new Paragraph({
                    children: [new TextRun({ text: "优势：", style: "HighlightText", size: 22 })]
                }),
                
                new Paragraph({
                    numbering: { reference: "pros-list", level: 0 },
                    children: [new TextRun({ text: "与 VS Code、JetBrains 等主流 IDE 无缝集成" })]
                }),
                new Paragraph({
                    numbering: { reference: "pros-list", level: 0 },
                    children: [new TextRun({ text: "代码补全速度快，响应延迟低" })]
                }),
                new Paragraph({
                    numbering: { reference: "pros-list", level: 0 },
                    children: [new TextRun({ text: "支持多种编程语言，社区活跃" })]
                }),
                new Paragraph({
                    numbering: { reference: "pros-list", level: 0 },
                    children: [new TextRun({ text: "GitHub Copilot Chat 提供对话式编程辅助" })]
                }),

                new Paragraph({
                    children: [new TextRun({ text: "劣势：", style: "HighlightText", size: 22 })]
                }),

                new Paragraph({
                    numbering: { reference: "cons-list", level: 0 },
                    children: [new TextRun({ text: "需要付费订阅，个人版 10 美元/月" })]
                }),
                new Paragraph({
                    numbering: { reference: "cons-list", level: 0 },
                    children: [new TextRun({ text: "某些复杂逻辑的理解能力有限" })]
                }),
                new Paragraph({
                    numbering: { reference: "cons-list", level: 0 },
                    children: [new TextRun({ text: "对私有代码库的依赖可能导致安全顾虑" })]
                }),

                new Paragraph({ children: [new TextRun({ text: "" })] }),

                new Paragraph({
                    heading: HeadingLevel.HEADING_2,
                    children: [new TextRun("3.2 Claude Code")]
                }),

                new Paragraph({
                    style: "MyQuote",
                    children: [new TextRun({ text: "Claude Code 是 Anthropic 推出的专业级编程助手，以其强大的推理能力和代码质量著称。", size: 20 })]
                }),

                new Paragraph({
                    children: [new TextRun({ text: "优势：", style: "HighlightText", size: 22 })]
                }),

                new Paragraph({
                    numbering: { reference: "pros-list", level: 0 },
                    children: [new TextRun({ text: "代码质量高，逻辑清晰" })]
                }),
                new Paragraph({
                    numbering: { reference: "pros-list", level: 0 },
                    children: [new TextRun({ text: "支持复杂的代码重构和架构设计" })]
                }),
                new Paragraph({
                    numbering: { reference: "pros-list", level: 0 },
                    children: [new TextRun({ text: "对长上下文有良好的支持" })]
                }),
                new Paragraph({
                    numbering: { reference: "pros-list", level: 0 },
                    children: [new TextRun({ text: "安全性和隐私保护较好" })]
                }),

                new Paragraph({
                    children: [new TextRun({ text: "劣势：", style: "HighlightText", size: 22 })]
                }),

                new Paragraph({
                    numbering: { reference: "cons-list", level: 0 },
                    children: [new TextRun({ text: "作为新工具，生态系统和插件相对较少" })]
                }),
                new Paragraph({
                    numbering: { reference: "cons-list", level: 0 },
                    children: [new TextRun({ text: "响应速度可能略慢于竞品" })]
                }),

                new Paragraph({ children: [new TextRun({ text: "" })] }),

                // 第四章：使用场景
                new Paragraph({
                    heading: HeadingLevel.HEADING_1,
                    children: [new TextRun("四、使用场景推荐")]
                }),

                new Paragraph({
                    children: [new TextRun({ text: "根据不同的开发需求，推荐使用不同的编程大模型：", size: 22 })]
                }),

                new Paragraph({
                    heading: HeadingLevel.HEADING_2,
                    children: [new TextRun("4.1 日常开发效率提升")]
                }),

                new Paragraph({
                    children: [new TextRun({ text: "推荐工具：", size: 22 })]
                }),

                new Paragraph({
                    children: [new TextRun({ text: "GitHub Copilot", bold: true, size: 22 })]
                }),
                new Paragraph({
                    children: [new TextRun({ text: "因其成熟的生态系统和快速的代码补全能力，非常适合日常开发使用。", size: 22 })]
                }),

                new Paragraph({
                    children: [new TextRun({ text: "" })]
                }),

                new Paragraph({
                    heading: HeadingLevel.HEADING_2,
                    children: [new TextRun("4.2 复杂项目重构")]
                }),

                new Paragraph({
                    children: [new TextRun({ text: "推荐工具：", size: 22 })]
                }),

                new Paragraph({
                    children: [new TextRun({ text: "Claude Code", bold: true, size: 22 })]
                }),
                new Paragraph({
                    children: [new TextRun({ text: "其强大的推理能力使其在处理复杂代码重构和架构设计时表现出色。", size: 22 })]
                }),

                new Paragraph({ children: [new TextRun({ text: "" })] }),

                // 第五章：总结
                new Paragraph({
                    heading: HeadingLevel.HEADING_1,
                    children: [new TextRun("五、总结与建议")]
                }),

                new Paragraph({
                    children: [new TextRun({ text: "AI 编程助手的选择应根据个人或团队的具体需求来决定。以下是一些建议：", size: 22 })]
                }),

                new Paragraph({
                    children: [new TextRun({ text: "关键考虑因素：", style: "HighlightText", size: 22 })]
                }),

                new Paragraph({
                    numbering: { reference: "features-bullets", level: 0 },
                    children: [new TextRun({ text: "开发环境兼容性" })]
                }),
                new Paragraph({
                    numbering: { reference: "features-bullets", level: 0 },
                    children: [new TextRun({ text: "预算和成本考虑" })]
                }),
                new Paragraph({
                    numbering: { reference: "features-bullets", level: 0 },
                    children: [new TextRun({ text: "特定编程语言的需求" })]
                }),
                new Paragraph({
                    numbering: { reference: "features-bullets", level: 0 },
                    children: [new TextRun({ text: "对代码质量和安全性的要求" })]
                }),
                new Paragraph({
                    numbering: { reference: "features-bullets", level: 0 },
                    children: [new TextRun({ text: "团队协作需求" })]
                }),

                new Paragraph({ children: [new TextRun({ text: "" })] }),

                new Paragraph({
                    alignment: AlignmentType.CENTER,
                    style: "MyQuote",
                    children: [new TextRun({ text: "最终，建议开发者在做出选择前，先利用各工具提供的免费试用期进行实际体验，以便做出最适合自己的选择。", size: 20 })]
                }),

                // 分页
                new Paragraph({
                    children: [new PageBreak()]
                }),

                // 附录
                new Paragraph({
                    heading: HeadingLevel.HEADING_1,
                    children: [new TextRun("附录：快速参考表")]
                }),

                new Paragraph({
                    children: [new TextRun({ text: "以下为各模型的价格和平台支持快速参考：", size: 22 })]
                }),

                createPricingTable(),

                new Paragraph({ children: [new TextRun({ text: "" })] }),

                new Paragraph({
                    style: "MyQuote",
                    children: [new TextRun({ text: "注：价格信息可能随时间变化，请以官方网站为准。", size: 18, color: "888888" })]
                })
            ]
        }]
    });

    // 生成文档
    const buffer = await Packer.toBuffer(doc);
    fs.writeFileSync("编程大模型对比.docx", buffer);
    console.log('文档已生成：编程大模型对比.docx');
}

function createComparisonTable() {
    const tableBorder = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
    const cellBorders = { top: tableBorder, bottom: tableBorder, left: tableBorder, right: tableBorder };

    return new Table({
        columnWidths: [1500, 1500, 2000, 2000, 2300],
        margins: { top: 100, bottom: 100, left: 180, right: 180 },
        rows: [
            new TableRow({
                tableHeader: true,
                children: [
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 1500, type: WidthType.DXA },
                        shading: { fill: "2E5090", type: ShadingType.CLEAR },
                        verticalAlign: VerticalAlign.CENTER,
                        children: [new Paragraph({
                            alignment: AlignmentType.CENTER,
                            children: [new TextRun({ text: "模型名称", bold: true, size: 20, color: "FFFFFF" })]
                        })]
                    }),
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 1500, type: WidthType.DXA },
                        shading: { fill: "2E5090", type: ShadingType.CLEAR },
                        verticalAlign: VerticalAlign.CENTER,
                        children: [new Paragraph({
                            alignment: AlignmentType.CENTER,
                            children: [new TextRun({ text: "开发商", bold: true, size: 20, color: "FFFFFF" })]
                        })]
                    }),
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 2000, type: WidthType.DXA },
                        shading: { fill: "2E5090", type: ShadingType.CLEAR },
                        verticalAlign: VerticalAlign.CENTER,
                        children: [new Paragraph({
                            alignment: AlignmentType.CENTER,
                            children: [new TextRun({ text: "核心功能", bold: true, size: 20, color: "FFFFFF" })]
                        })]
                    }),
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 2000, type: WidthType.DXA },
                        shading: { fill: "2E5090", type: ShadingType.CLEAR },
                        verticalAlign: VerticalAlign.CENTER,
                        children: [new Paragraph({
                            alignment: AlignmentType.CENTER,
                            children: [new TextRun({ text: "支持语言", bold: true, size: 20, color: "FFFFFF" })]
                        })]
                    }),
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 2300, type: WidthType.DXA },
                        shading: { fill: "2E5090", type: ShadingType.CLEAR },
                        verticalAlign: VerticalAlign.CENTER,
                        children: [new Paragraph({
                            alignment: AlignmentType.CENTER,
                            children: [new TextRun({ text: "IDE 支持", bold: true, size: 20, color: "FFFFFF" })]
                        })]
                    })
                ]
            }),
            createTableRow("GitHub Copilot", "GitHub/OpenAI", "代码补全、Chat、PR 摘要", "所有主流语言", "VS Code、JetBrains、Neovim", cellBorders),
            createTableRow("Claude Code", "Anthropic", "代码生成、重构、架构设计", "所有主流语言", "VS Code、JetBrains", cellBorders),
            createTableRow("Cursor", "Anthropic/ Cursor", "AI 优先编辑器、代码库索引", "所有主流语言", "仅 Cursor 编辑器", cellBorders),
            createTableRow("ChatGPT", "OpenAI", "对话编程、代码解释、调试", "所有主流语言", "多平台 Web", cellBorders),
            createTableRow("Tabnine", "Tabnine", "代码补全、自定义模型", "所有主流语言", "VS Code、JetBrains、Vim", cellBorders),
            createTableRow("Codeium", "Codeium", "代码补全、聊天助手", "所有主流语言", "VS Code、JetBrains", cellBorders)
        ]
    });
}

function createTableRow(model, developer, features, languages, ide, cellBorders) {
    return new TableRow({
        children: [
            new TableCell({
                borders: cellBorders,
                width: { size: 1500, type: WidthType.DXA },
                children: [new Paragraph({
                    alignment: AlignmentType.LEFT,
                    children: [new TextRun({ text: model, size: 20, bold: true })]
                })]
            }),
            new TableCell({
                borders: cellBorders,
                width: { size: 1500, type: WidthType.DXA },
                children: [new Paragraph({
                    alignment: AlignmentType.LEFT,
                    children: [new TextRun({ text: developer, size: 20 })]
                })]
            }),
            new TableCell({
                borders: cellBorders,
                width: { size: 2000, type: WidthType.DXA },
                children: [new Paragraph({
                    alignment: AlignmentType.LEFT,
                    children: [new TextRun({ text: features, size: 20 })]
                })]
            }),
            new TableCell({
                borders: cellBorders,
                width: { size: 2000, type: WidthType.DXA },
                children: [new Paragraph({
                    alignment: AlignmentType.LEFT,
                    children: [new TextRun({ text: languages, size: 20 })]
                })]
            }),
            new TableCell({
                borders: cellBorders,
                width: { size: 2300, type: WidthType.DXA },
                children: [new Paragraph({
                    alignment: AlignmentType.LEFT,
                    children: [new TextRun({ text: ide, size: 20 })]
                })]
            })
        ]
    });
}

function createPricingTable() {
    const tableBorder = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
    const cellBorders = { top: tableBorder, bottom: tableBorder, left: tableBorder, right: tableBorder };

    return new Table({
        columnWidths: [2000, 2000, 2000, 2000],
        margins: { top: 100, bottom: 100, left: 180, right: 180 },
        rows: [
            new TableRow({
                tableHeader: true,
                children: [
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 2000, type: WidthType.DXA },
                        shading: { fill: "3D6B99", type: ShadingType.CLEAR },
                        verticalAlign: VerticalAlign.CENTER,
                        children: [new Paragraph({
                            alignment: AlignmentType.CENTER,
                            children: [new TextRun({ text: "模型", bold: true, size: 20, color: "FFFFFF" })]
                        })]
                    }),
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 2000, type: WidthType.DXA },
                        shading: { fill: "3D6B99", type: ShadingType.CLEAR },
                        verticalAlign: VerticalAlign.CENTER,
                        children: [new Paragraph({
                            alignment: AlignmentType.CENTER,
                            children: [new TextRun({ text: "个人版价格", bold: true, size: 20, color: "FFFFFF" })]
                        })]
                    }),
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 2000, type: WidthType.DXA },
                        shading: { fill: "3D6B99", type: ShadingType.CLEAR },
                        verticalAlign: VerticalAlign.CENTER,
                        children: [new Paragraph({
                            alignment: AlignmentType.CENTER,
                            children: [new TextRun({ text: "团队版价格", bold: true, size: 20, color: "FFFFFF" })]
                        })]
                    }),
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 2000, type: WidthType.DXA },
                        shading: { fill: "3D6B99", type: ShadingType.CLEAR },
                        verticalAlign: VerticalAlign.CENTER,
                        children: [new Paragraph({
                            alignment: AlignmentType.CENTER,
                            children: [new TextRun({ text: "免费版", bold: true, size: 20, color: "FFFFFF" })]
                        })]
                    })
                ]
            }),
            new TableRow({
                children: [
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 2000, type: WidthType.DXA },
                        children: [new Paragraph({ alignment: AlignmentType.LEFT, children: [new TextRun({ text: "GitHub Copilot", size: 20, bold: true })] })]
                    }),
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 2000, type: WidthType.DXA },
                        children: [new Paragraph({ alignment: AlignmentType.LEFT, children: [new TextRun({ text: "$10/月", size: 20 })] })]
                    }),
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 2000, type: WidthType.DXA },
                        children: [new Paragraph({ alignment: AlignmentType.LEFT, children: [new TextRun({ text: "$19/月/用户", size: 20 })] })]
                    }),
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 2000, type: WidthType.DXA },
                        children: [new Paragraph({ alignment: AlignmentType.LEFT, children: [new TextRun({ text: "学生/教师免费", size: 20 })] })]
                    })
                ]
            }),
            new TableRow({
                children: [
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 2000, type: WidthType.DXA },
                        children: [new Paragraph({ alignment: AlignmentType.LEFT, children: [new TextRun({ text: "Claude Code", size: 20, bold: true })] })]
                    }),
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 2000, type: WidthType.DXA },
                        children: [new Paragraph({ alignment: AlignmentType.LEFT, children: [new TextRun({ text: "$20/月", size: 20 })] })]
                    }),
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 2000, type: WidthType.DXA },
                        children: [new Paragraph({ alignment: AlignmentType.LEFT, children: [new TextRun({ text: "$25/月/用户", size: 20 })] })]
                    }),
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 2000, type: WidthType.DXA },
                        children: [new Paragraph({ alignment: AlignmentType.LEFT, children: [new TextRun({ text: "免费版可用", size: 20 })] })]
                    })
                ]
            }),
            new TableRow({
                children: [
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 2000, type: WidthType.DXA },
                        children: [new Paragraph({ alignment: AlignmentType.LEFT, children: [new TextRun({ text: "Tabnine", size: 20, bold: true })] })]
                    }),
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 2000, type: WidthType.DXA },
                        children: [new Paragraph({ alignment: AlignmentType.LEFT, children: [new TextRun({ text: "$12/月", size: 20 })] })]
                    }),
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 2000, type: WidthType.DXA },
                        children: [new Paragraph({ alignment: AlignmentType.LEFT, children: [new TextRun({ text: "$19/月/用户", size: 20 })] })]
                    }),
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 2000, type: WidthType.DXA },
                        children: [new Paragraph({ alignment: AlignmentType.LEFT, children: [new TextRun({ text: "基础版免费", size: 20 })] })]
                    })
                ]
            }),
            new TableRow({
                children: [
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 2000, type: WidthType.DXA },
                        children: [new Paragraph({ alignment: AlignmentType.LEFT, children: [new TextRun({ text: "Codeium", size: 20, bold: true })] })]
                    }),
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 2000, type: WidthType.DXA },
                        children: [new Paragraph({ alignment: AlignmentType.LEFT, children: [new TextRun({ text: "免费", size: 20 })] })]
                    }),
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 2000, type: WidthType.DXA },
                        children: [new Paragraph({ alignment: AlignmentType.LEFT, children: [new TextRun({ text: "联系销售", size: 20 })] })]
                    }),
                    new TableCell({
                        borders: cellBorders,
                        width: { size: 2000, type: WidthType.DXA },
                        children: [new Paragraph({ alignment: AlignmentType.LEFT, children: [new TextRun({ text: "完全免费", size: 20 })] })]
                    })
                ]
            })
        ]
    });
}

generateModelComparisonDocx().catch(console.error);
