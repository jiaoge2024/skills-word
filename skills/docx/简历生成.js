const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, 
        HeadingLevel, AlignmentType, BorderStyle, WidthType, ShadingType, 
        VerticalAlign, TabStopType, TabStopPosition, ImageRun } = require('docx');
const fs = require('fs');

async function generateResume() {
    const doc = new Document({
        styles: {
            default: {
                document: {
                    run: { font: "Microsoft YaHei", size: 20 }
                }
            },
            paragraphStyles: [
                {
                    id: "Name",
                    name: "Name",
                    basedOn: "Normal",
                    run: { size: 44, bold: true, color: "000000", font: "Microsoft YaHei" },
                    paragraph: { spacing: { after: 0 } }
                },
                {
                    id: "JobTitle",
                    name: "JobTitle",
                    basedOn: "Normal",
                    run: { size: 24, color: "666666", font: "Microsoft YaHei" },
                    paragraph: { spacing: { after: 100 } }
                },
                {
                    id: "SectionTitle",
                    name: "SectionTitle",
                    basedOn: "Normal",
                    run: { size: 22, bold: true, color: "0066CC", font: "Microsoft YaHei" },
                    paragraph: { spacing: { before: 200, after: 120 } }
                },
                {
                    id: "NormalText",
                    name: "NormalText",
                    basedOn: "Normal",
                    run: { size: 20, color: "333333", font: "Microsoft YaHei" },
                    paragraph: { spacing: { after: 60 } }
                },
                {
                    id: "CompanyRole",
                    name: "CompanyRole",
                    basedOn: "Normal",
                    run: { size: 20, bold: true, color: "000000", font: "Microsoft YaHei" },
                    paragraph: { spacing: { after: 30 } }
                },
                {
                    id: "DateLocation",
                    name: "DateLocation",
                    basedOn: "Normal",
                    run: { size: 18, italics: true, color: "666666", font: "Microsoft YaHei" },
                    paragraph: { spacing: { after: 60 } }
                },
                {
                    id: "SkillTitle",
                    name: "SkillTitle",
                    basedOn: "Normal",
                    run: { size: 18, bold: true, color: "0066CC", font: "Microsoft YaHei" },
                    paragraph: { spacing: { before: 120, after: 60 } }
                },
                {
                    id: "SkillItem",
                    name: "SkillItem",
                    basedOn: "Normal",
                    run: { size: 18, color: "333333", font: "Microsoft YaHei" },
                    paragraph: { spacing: { after: 40 } }
                },
                {
                    id: "ContactItem",
                    name: "ContactItem",
                    basedOn: "Normal",
                    run: { size: 18, color: "333333", font: "Microsoft YaHei" },
                    paragraph: { spacing: { after: 40 } }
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
                // 顶部个人信息
                new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [new TextRun({ text: "张 明 伟", style: "Name" })]
                }),
                new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [new TextRun({ text: "高级软件工程师 | 期望薪资：35K-50K/月", style: "JobTitle" })]
                }),

                // 联系信息
                new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { after: 200 },
                    children: [
                        new TextRun({ text: "📍 北京市朝阳区建国路 | ", style: "ContactItem" }),
                        new TextRun({ text: "📱 138-0013-8000 | ", style: "ContactItem" }),
                        new TextRun({ text: "📧 zhangmingwei@email.com", style: "ContactItem" })
                    ]
                }),

                // 职业概述
                new Paragraph({
                    children: [
                        new TextRun({ text: "职业概述", style: "SectionTitle" })
                    ]
                }),
                new Paragraph({
                    children: [
                        new TextRun({ text: "6年前端开发经验，3年团队管理经验。深入理解React生态系统，有大规模应用架构设计经验。熟悉微服务架构和DevOps流程，具备全栈开发能力。注重代码质量和性能优化，有良好的工程化思维。善于团队协作，具备良好的沟通能力和问题解决能力。", style: "NormalText" })
                    ]
                }),

                // 工作经历
                new Paragraph({
                    children: [
                        new TextRun({ text: "工作经历", style: "SectionTitle" })
                    ]
                }),

                // 字节跳动
                new Paragraph({
                    children: [
                        new TextRun({ text: "字节跳动", style: "CompanyRole" }),
                        new TextRun({ text: "\t\t\t\t\t\t\t", tabStops: [{ type: TabStopType.LEFT, position: 6000 }] }),
                        new TextRun({ text: "2022.03 - 至今", style: "DateLocation" })
                    ]
                }),
                new Paragraph({
                    children: [
                        new TextRun({ text: "高级前端工程师 | 北京", italics: true, color: "666666", size: 18 })
                    ]
                }),
                createAchievement("负责抖音电商核心交易系统的前端架构设计与开发"),
                createAchievement("主导团队从Vue 2迁移到React 18，提升30%开发效率"),
                createAchievement("设计并实现微前端架构，支持多团队并行开发"),
                createAchievement("优化页面加载性能，首屏渲染时间从3s降至1.2s"),
                createAchievement("带领5人团队完成多个重要版本迭代"),

                // 阿里巴巴
                new Paragraph({
                    spacing: { before: 120 },
                    children: [
                        new TextRun({ text: "阿里巴巴", style: "CompanyRole" }),
                        new TextRun({ text: "\t\t\t\t\t\t\t", tabStops: [{ type: TabStopType.LEFT, position: 6000 }] }),
                        new TextRun({ text: "2019.07 - 2022.02", style: "DateLocation" })
                    ]
                }),
                new Paragraph({
                    children: [
                        new TextRun({ text: "中级前端工程师 | 杭州", italics: true, color: "666666", size: 18 })
                    ]
                }),
                createAchievement("参与淘宝详情页重构项目，提升页面响应速度40%"),
                createAchievement("负责手淘Native与H5混合开发框架的维护"),
                createAchievement("建立前端组件库，统一团队UI规范"),
                createAchievement("参与日常code review，提升代码质量"),

                // 项目经验
                new Paragraph({
                    children: [
                        new TextRun({ text: "项目经验", style: "SectionTitle" })
                    ]
                }),

                // 项目1
                new Paragraph({
                    children: [
                        new TextRun({ text: "电商交易平台重构", style: "CompanyRole" }),
                        new TextRun({ text: "\t\t\t\t\t\t\t", tabStops: [{ type: TabStopType.LEFT, position: 6000 }] }),
                        new TextRun({ text: "2022.03 - 至今", style: "DateLocation" })
                    ]
                }),
                new Paragraph({
                    children: [
                        new TextRun({ text: "技术栈：React 18 + TypeScript + Redux Toolkit + Webpack", style: "NormalText" })
                    ]
                }),
                createProjectBullet("负责电商核心交易链路的前端架构设计和开发"),
                createProjectBullet("实现订单创建、支付、退款等核心业务流程"),
                createProjectBullet("设计状态管理方案，解决复杂业务状态同步问题"),
                createProjectBullet("搭建自动化测试框架，单元测试覆盖率提升至85%"),
                createProjectBullet("项目上线后，系统可用性达到99.99%"),

                // 项目2
                new Paragraph({
                    spacing: { before: 120 },
                    children: [
                        new TextRun({ text: "企业级低代码平台", style: "CompanyRole" }),
                        new TextRun({ text: "\t\t\t\t\t\t\t", tabStops: [{ type: TabStopType.LEFT, position: 6000 }] }),
                        new TextRun({ text: "2021.06 - 2022.02", style: "DateLocation" })
                    ]
                }),
                new Paragraph({
                    children: [
                        new TextRun({ text: "技术栈：React + DND Kit + JSON Schema + Node.js", style: "NormalText" })
                    ]
                }),
                createProjectBullet("主导低代码拖拽编辑器核心模块开发"),
                createProjectBullet("设计动态表单渲染引擎，支持20+组件类型"),
                createProjectBullet("实现表单校验、联动、依赖等复杂逻辑"),
                createProjectBullet("产品上线后，客户表单配置效率提升60%"),

                // 专业技能
                new Paragraph({
                    children: [
                        new TextRun({ text: "专业技能", style: "SectionTitle" })
                    ]
                }),

                // 技能表格
                new Table({
                    columnWidths: [3000, 3000, 3000],
                    rows: [
                        new TableRow({
                            children: [
                                new TableCell({
                                    children: [
                                        new Paragraph({
                                            children: [
                                                new TextRun({ text: "前端开发", bold: true, size: 20 })
                                            ]
                                        }),
                                        new Paragraph({
                                            children: [
                                                new TextRun({ text: "React / Next.js", size: 18 })
                                            ]
                                        }),
                                        new Paragraph({
                                            children: [
                                                new TextRun({ text: "TypeScript", size: 18 })
                                            ]
                                        }),
                                        new Paragraph({
                                            children: [
                                                new TextRun({ text: "Redux / React Query", size: 18 })
                                            ]
                                        }),
                                        new Paragraph({
                                            children: [
                                                new TextRun({ text: "Ant Design / MUI", size: 18 })
                                            ]
                                        })
                                    ]
                                }),
                                new TableCell({
                                    children: [
                                        new Paragraph({
                                            children: [
                                                new TextRun({ text: "后端开发", bold: true, size: 20 })
                                            ]
                                        }),
                                        new Paragraph({
                                            children: [
                                                new TextRun({ text: "Node.js / NestJS", size: 18 })
                                            ]
                                        }),
                                        new Paragraph({
                                            children: [
                                                new TextRun({ text: "Python / Django", size: 18 })
                                            ]
                                        }),
                                        new Paragraph({
                                            children: [
                                                new TextRun({ text: "MySQL / MongoDB", size: 18 })
                                            ]
                                        }),
                                        new Paragraph({
                                            children: [
                                                new TextRun({ text: "Redis / RabbitMQ", size: 18 })
                                            ]
                                        })
                                    ]
                                }),
                                new TableCell({
                                    children: [
                                        new Paragraph({
                                            children: [
                                                new TextRun({ text: "DevOps", bold: true, size: 20 })
                                            ]
                                        }),
                                        new Paragraph({
                                            children: [
                                                new TextRun({ text: "Docker / Kubernetes", size: 18 })
                                            ]
                                        }),
                                        new Paragraph({
                                            children: [
                                                new TextRun({ text: "CI/CD / GitHub Actions", size: 18 })
                                            ]
                                        }),
                                        new Paragraph({
                                            children: [
                                                new TextRun({ text: "AWS / 阿里云", size: 18 })
                                            ]
                                        }),
                                        new Paragraph({
                                            children: [
                                                new TextRun({ text: "Git / VS Code", size: 18 })
                                            ]
                                        })
                                    ]
                                })
                            ]
                        })
                    ]
                }),

                // 教育背景
                new Paragraph({
                    children: [
                        new TextRun({ text: "教育背景", style: "SectionTitle" })
                    ]
                }),
                new Paragraph({
                    children: [
                        new TextRun({ text: "北京大学", style: "CompanyRole" }),
                        new TextRun({ text: "\t\t\t\t\t\t\t", tabStops: [{ type: TabStopType.LEFT, position: 6000 }] }),
                        new TextRun({ text: "2015.09 - 2019.06", style: "DateLocation" })
                    ]
                }),
                new Paragraph({
                    children: [
                        new TextRun({ text: "计算机科学与技术 硕士", italics: true, color: "666666", size: 18 })
                    ]
                }),

                // 证书荣誉
                new Paragraph({
                    children: [
                        new TextRun({ text: "证书与荣誉", style: "SectionTitle" })
                    ]
                }),
                new Paragraph({
                    children: [
                        new TextRun({ text: "• AWS Certified Solutions Architect - Professional", style: "NormalText" })
                    ]
                }),
                new Paragraph({
                    children: [
                        new TextRun({ text: "• 阿里云云计算专业认证（ACP）", style: "NormalText" })
                    ]
                }),
                new Paragraph({
                    children: [
                        new TextRun({ text: "• 字节跳动年度最佳技术贡献奖", style: "NormalText" })
                    ]
                }),
                new Paragraph({
                    children: [
                        new TextRun({ text: "• 北京大学优秀毕业生", style: "NormalText" })
                    ]
                }),

                // 自我评价
                new Paragraph({
                    children: [
                        new TextRun({ text: "自我评价", style: "SectionTitle" })
                    ]
                }),
                new Paragraph({
                    children: [
                        new TextRun({ text: "• ", size: 20 }),
                        new TextRun({ text: "具备", size: 20 }),
                        new TextRun({ text: "6 年", bold: true, size: 20 }),
                        new TextRun({ text: "前端开发经验，3 年团队管理经验", size: 20 })
                    ]
                }),
                new Paragraph({
                    children: [
                        new TextRun({ text: "• ", size: 20 }),
                        new TextRun({ text: "深入理解 React 生态系统，有大规模应用架构设计经验", size: 20 })
                    ]
                }),
                new Paragraph({
                    children: [
                        new TextRun({ text: "• ", size: 20 }),
                        new TextRun({ text: "熟悉微服务架构和 DevOps 流程，具备全栈开发能力", size: 20 })
                    ]
                }),
                new Paragraph({
                    children: [
                        new TextRun({ text: "• ", size: 20 }),
                        new TextRun({ text: "注重代码质量和性能优化，有良好的工程化思维", size: 20 })
                    ]
                }),
                new Paragraph({
                    children: [
                        new TextRun({ text: "• ", size: 20 }),
                        new TextRun({ text: "善于团队协作，具备良好的沟通能力和问题解决能力", size: 20 })
                    ]
                })
            ]
        }]
    });

    const buffer = await Packer.toBuffer(doc);
    fs.writeFileSync("简历_张明伟.docx", buffer);
    console.log('简历已生成：简历_张明伟.docx');
}

function createAchievement(text) {
    return new Paragraph({
        indent: { left: 360, hanging: 0 },
        children: [
            new TextRun({ text: "• ", bold: true, color: "0066CC", size: 20 }),
            new TextRun({ text: text, style: "NormalText" })
        ]
    });
}

function createProjectBullet(text) {
    return new Paragraph({
        indent: { left: 360, hanging: 0 },
        children: [
            new TextRun({ text: "▸ ", bold: true, color: "0066CC", size: 20 }),
            new TextRun({ text: text, style: "NormalText" })
        ]
    });
}

generateResume().catch(console.error);
