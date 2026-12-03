export type ToolStepCategory = 'read' | 'write' | 'visual' | 'plan' | 'search' | 'system' | 'agents'

interface ToolLabelEntry {
  readonly running: string
  readonly done: string
  readonly category: ToolStepCategory
}

const TOOL_LABELS: Record<string, ToolLabelEntry> = {

  office_get_context: { running: '正在读取文档上下文', done: '已读取文档上下文', category: 'read' },
  office_read: { running: '正在读取参考材料', done: '已读取参考材料', category: 'read' },
  office_find: { running: '正在检索相关内容', done: '已完成内容检索', category: 'search' },
  office_save: { running: '正在保存文档', done: '已保存文档', category: 'system' },
  office_source_read: { running: '正在读取文档源码', done: '已读取文档源码', category: 'read' },
  office_rename_document: { running: '正在重命名文档', done: '已重命名文档', category: 'system' },
  models_capabilities: { running: '正在检查模型能力', done: '已检查模型能力', category: 'system' },
  skills_list: { running: '正在查看可用技能', done: '已查看可用技能', category: 'system' },
  skills_load: { running: '正在加载专业技能规范', done: '已加载专业技能规范', category: 'plan' },
  load_guide: { running: '正在查阅操作指南', done: '已查阅操作指南', category: 'plan' },
  ask_user_question: { running: '等待你的选择与确认', done: '已收集你的需求确认', category: 'plan' },
  ask_clarification: { running: '等待你的需求确认', done: '已收集你的需求确认', category: 'plan' },
  context_reference_read: { running: '正在读取关联引用', done: '已读取关联引用', category: 'read' },
  resource_read: { running: '正在读取参考资源', done: '已读取参考资源', category: 'read' },
  resource_search: { running: '正在检索参考资源', done: '已完成参考资源检索', category: 'search' },
  resource_describe_image: { running: '正在解析图像内容', done: '已完成图像内容解析', category: 'visual' },
  read_attachment: { running: '正在读取附件内容', done: '已读取附件内容', category: 'read' },
  read_knowledge_file: { running: '正在查阅知识库文档', done: '已查阅知识库文档', category: 'read' },
  search_knowledge_base: { running: '正在检索本地知识库', done: '已完成知识库检索', category: 'search' },
  legacy_history_read: { running: '正在查阅历史记录', done: '已查阅历史记录', category: 'read' },
  open_documents: { running: '正在查看已打开文档', done: '已查看已打开文档', category: 'read' },
  open_in_neuprose: { running: '正在应用中打开文档', done: '已在应用中打开文档', category: 'system' },
  get_app_info: { running: '正在获取应用环境信息', done: '已获取应用环境信息', category: 'system' },
  convert_document: { running: '正在转换文档格式', done: '已完成文档格式转换', category: 'write' },
  workflow_create_target: { running: '正在创建跨格式目标文档', done: '已创建跨格式目标文档', category: 'plan' },
  workflow_inspect: { running: '正在检查协同任务产出', done: '已检查协同任务产出', category: 'system' },
  workflow_cancel: { running: '正在停止协同目标任务', done: '已停止协同目标任务', category: 'system' },

  web_search: { running: '正在搜索网页资料', done: '已完成网页搜索', category: 'search' },
  web_fetch: { running: '正在读取网页正文', done: '已读取网页正文', category: 'read' },
  image_search: { running: '正在检索配图素材', done: '已完成配图检索', category: 'search' },
  generate_image: { running: '正在生成配图', done: '已生成配图', category: 'visual' },
  image_generate: { running: '正在绘制视觉样张', done: '已绘制视觉样张', category: 'visual' },
  image_describe: { running: '正在进行视觉审美质检', done: '已完成视觉质检', category: 'visual' },
  read_image: { running: '正在查看页面图像', done: '已查看页面图像', category: 'visual' },
  analyze_media: { running: '正在分析多媒体素材', done: '已完成素材分析', category: 'visual' },
  insert_image: { running: '正在插入图片', done: '已插入图片', category: 'write' },
  insert_picture: { running: '正在插入图片', done: '已插入图片', category: 'write' },
  insert_web_image: { running: '正在插入网络配图', done: '已插入网络配图', category: 'write' },
  replace_image: { running: '正在替换图片', done: '已替换图片', category: 'write' },
  delete_image: { running: '正在删除图片', done: '已删除图片', category: 'write' },
  crop_image: { running: '正在裁剪图片', done: '已完成图片裁剪', category: 'visual' },
  rotate_image: { running: '正在旋转图片', done: '已旋转图片', category: 'visual' },
  flip_image: { running: '正在翻转图片', done: '已翻转图片', category: 'visual' },
  transform_image: { running: '正在调整图片尺寸', done: '已调整图片尺寸', category: 'visual' },
  remove_image_background: { running: '正在去除图片背景', done: '已去除图片背景', category: 'visual' },

  get_document_context: { running: '正在读取文档结构', done: '已读取文档结构', category: 'read' },
  get_outline: { running: '正在读取文档大纲', done: '已读取文档大纲', category: 'read' },
  read_document: { running: '正在读取文档内容', done: '已读取文档内容', category: 'read' },
  read_blocks: { running: '正在读取文档段落', done: '已读取文档段落', category: 'read' },
  read_source: { running: '正在读取 Markdown 源码', done: '已读取 Markdown 源码', category: 'read' },
  read_frontmatter: { running: '正在读取文档属性头', done: '已读取文档属性头', category: 'read' },
  read_comments: { running: '正在读取批注列表', done: '已读取批注列表', category: 'read' },
  read_revisions: { running: '正在读取修订记录', done: '已读取修订记录', category: 'read' },
  read_styles: { running: '正在读取样式定义', done: '已读取样式定义', category: 'read' },
  read_formats: { running: '正在读取段落格式', done: '已读取段落格式', category: 'read' },
  search_text: { running: '正在查找文本位置', done: '已完成文本查找', category: 'search' },
  insert_content: { running: '正在写入文档内容', done: '已写入文档内容', category: 'write' },
  insert_text: { running: '正在插入正文文本', done: '已插入正文文本', category: 'write' },
  insert_text_box: { running: '正在插入文本框', done: '已插入文本框', category: 'write' },
  write_document: { running: '正在流式撰写正文', done: '已完成正文撰写', category: 'write' },
  replace_blocks: { running: '正在改写指定段落', done: '已改写指定段落', category: 'write' },
  replace_selection: { running: '正在润色选中文本', done: '已润色选中文本', category: 'write' },
  edit_block: { running: '正在调整段落内容', done: '已调整段落内容', category: 'write' },
  edit_text: { running: '正在修改文字内容', done: '已修改文字内容', category: 'write' },
  move_text_block: { running: '正在调整段落顺序', done: '已调整段落顺序', category: 'write' },
  apply_ops: { running: '正在应用文档排版编辑', done: '已应用文档排版编辑', category: 'write' },
  source_patch: { running: '正在修改 Markdown 源码', done: '已修改 Markdown 源码', category: 'write' },
  propose_operations: { running: '正在生成文档编辑方案', done: '已生成文档编辑方案', category: 'plan' },
  check_document: { running: '正在核查文档排版质量', done: '已完成排版质量核查', category: 'system' },
  docs_read: { running: '正在读取 Word 文档', done: '已读取 Word 文档', category: 'read' },
  docs_apply: { running: '正在应用 Word 修改', done: '已应用 Word 修改', category: 'write' },
  docs_check: { running: '正在检查 Word 文档规范', done: '已完成 Word 文档检查', category: 'system' },
  docs_operation_guide: { running: '正在查阅 Word 操作规范', done: '已查阅 Word 操作规范', category: 'plan' },
  docs_set_font: { running: '正在设置字体格式', done: '已设置字体格式', category: 'write' },
  docs_set_paragraph: { running: '正在设置段落排版', done: '已设置段落排版', category: 'write' },
  docs_set_heading: { running: '正在设置标题层级', done: '已设置标题层级', category: 'write' },
  docs_set_list: { running: '正在设置项目符号与编号', done: '已设置列表样式', category: 'write' },
  docs_insert_table: { running: '正在插入文档表格', done: '已插入文档表格', category: 'write' },
  docs_delete_blocks: { running: '正在删除指定段落', done: '已删除指定段落', category: 'write' },
  docs_word_count: { running: '正在统计文档字数', done: '已完成字数统计', category: 'read' },
  docs_insert_toc: { running: '正在插入文档目录', done: '已插入文档目录', category: 'write' },
  docs_batch_replace: { running: '正在批量替换文档内容', done: '已完成批量替换', category: 'write' },
  define_style: { running: '正在定义文档样式', done: '已定义文档样式', category: 'write' },
  list_styles: { running: '正在查看可用样式', done: '已查看可用样式', category: 'read' },
  list_style_templates: { running: '正在查看样式模板', done: '已查看样式模板', category: 'read' },
  save_style_template: { running: '正在保存样式模板', done: '已保存样式模板', category: 'write' },
  set_header_footer: { running: '正在设置页眉页脚', done: '已设置页眉页脚', category: 'write' },
  set_watermark: { running: '正在设置文档水印', done: '已设置文档水印', category: 'write' },
  set_page_setup: { running: '正在配置页面版式', done: '已配置页面版式', category: 'write' },
  insert_footnote: { running: '正在插入脚注', done: '已插入脚注', category: 'write' },
  insert_endnote: { running: '正在插入尾注', done: '已插入尾注', category: 'write' },
  insert_section_break: { running: '正在插入分节符', done: '已插入分节符', category: 'write' },
  insert_blank_page: { running: '正在插入空白页', done: '已插入空白页', category: 'write' },
  add_comment: { running: '正在添加文档批注', done: '已添加文档批注', category: 'write' },
  reply_comment: { running: '正在回复批注', done: '已回复批注', category: 'write' },
  resolve_comment: { running: '正在标记解决批注', done: '已解决批注', category: 'write' },
  delete_comment: { running: '正在删除批注', done: '已删除批注', category: 'write' },
  accept_changes: { running: '正在接受修订', done: '已接受修订', category: 'write' },
  reject_changes: { running: '正在拒绝修订', done: '已拒绝修订', category: 'write' },
  create_docx: { running: '正在生成 Word 文件', done: '已生成 Word 文件', category: 'write' },

  get_workbook_context: { running: '正在读取工作簿结构', done: '已读取工作簿结构', category: 'read' },
  read_sheet: { running: '正在读取工作表数据', done: '已读取工作表数据', category: 'read' },
  read_cells: { running: '正在读取单元格区域', done: '已读取单元格区域', category: 'read' },
  read_range: { running: '正在读取指定数据区', done: '已读取指定数据区', category: 'read' },
  read_sheet_features: { running: '正在分析表格公式与格式', done: '已分析表格公式与格式', category: 'read' },
  read_notes: { running: '正在读取单元格批注', done: '已读取单元格批注', category: 'read' },
  find_cells: { running: '正在查找匹配单元格', done: '已定位匹配单元格', category: 'search' },
  select_range: { running: '正在定位选中数据区', done: '已定位选中数据区', category: 'read' },
  patch_cells: { running: '正在流式写入单元格', done: '已更新单元格数据', category: 'write' },
  apply_sheet_ops: { running: '正在应用表格结构与格式操作', done: '已应用表格操作', category: 'write' },
  sheet_read: { running: '正在读取表格内容', done: '已读取表格内容', category: 'read' },
  sheet_apply: { running: '正在应用表格修改', done: '已应用表格修改', category: 'write' },
  sheet_check: { running: '正在校验公式与引用完整性', done: '已完成表格公式校验', category: 'system' },
  sheet_links: { running: '正在分析跨表数据关联', done: '已分析跨表数据关联', category: 'read' },
  aggregate_range: { running: '正在计算区域汇总指标', done: '已完成区域汇总计算', category: 'read' },
  trace_precedents: { running: '正在追踪公式引用源', done: '已追踪公式引用源', category: 'search' },
  trace_dependents: { running: '正在追踪公式受影响单元格', done: '已追踪受影响单元格', category: 'search' },
  insert_chart: { running: '正在创建数据图表', done: '已创建数据图表', category: 'visual' },
  edit_chart: { running: '正在调整数据图表', done: '已调整数据图表', category: 'visual' },
  fill_template: { running: '正在按模板填充数据', done: '已完成模板数据填充', category: 'write' },
  merge_attached_workbooks: { running: '正在合并关联工作簿', done: '已合并关联工作簿', category: 'write' },
  add_note: { running: '正在添加单元格备注', done: '已添加单元格备注', category: 'write' },
  reply_note: { running: '正在回复单元格备注', done: '已回复单元格备注', category: 'write' },
  edit_note: { running: '正在编辑单元格备注', done: '已编辑单元格备注', category: 'write' },
  delete_note: { running: '正在删除单元格备注', done: '已删除单元格备注', category: 'write' },
  create_xlsx: { running: '正在生成 Excel 文件', done: '已生成 Excel 文件', category: 'write' },

  slides_capture_annotated_page: { running: '正在截取带标注页面视图', done: '已截取带标注页面视图', category: 'visual' },
  slides_read: { running: '正在读取幻灯片页面结构', done: '已读取幻灯片页面结构', category: 'read' },
  slides_operation_guide: { running: '正在查阅幻灯片规范', done: '已查阅幻灯片规范', category: 'plan' },
  slides_apply_txn: { running: '正在更新幻灯片元素', done: '已更新幻灯片元素', category: 'write' },
  slides_adjust_element_box: { running: '正在调整幻灯片元素位置', done: '已调整幻灯片元素位置', category: 'write' },
  slides_apply: { running: '正在应用幻灯片修改', done: '已应用幻灯片修改', category: 'write' },
  slides_render: { running: '正在渲染幻灯片页面', done: '已完成幻灯片渲染', category: 'visual' },
  slides_audit: { running: '正在审计页面版式与溢出', done: '已完成页面版式审计', category: 'system' },
  slides_check: { running: '正在验收演示文稿规范', done: '已完成演示文稿验收', category: 'system' },
  slides_replace: { running: '正在替换幻灯片页面', done: '已替换幻灯片页面', category: 'write' },
  slides_commit_receipt: { running: '正在确认幻灯片变更凭证', done: '已确认幻灯片变更凭证', category: 'system' },
  read_deck: { running: '正在读取整份演示文稿', done: '已读取演示文稿结构', category: 'read' },
  read_slide: { running: '正在读取单页幻灯片', done: '已读取单页幻灯片', category: 'read' },
  plan_deck: { running: '正在规划演示大纲与版式', done: '已完成演示大纲规划', category: 'plan' },
  generate_deck: { running: '正在生成整份演示文稿', done: '已生成演示文稿', category: 'write' },
  regenerate_slide: { running: '正在重新设计单页版式', done: '已完成单页版式重绘', category: 'write' },
  apply_slide_ops: { running: '正在编辑幻灯片对象', done: '已完成幻灯片对象编辑', category: 'write' },
  deck_start: { running: '正在初始化演示文稿框架', done: '已初始化演示文稿框架', category: 'plan' },
  deck_page: { running: '正在构建幻灯片单页', done: '已构建幻灯片单页', category: 'write' },
  deck_replace: { running: '正在局部更新演示页', done: '已局部更新演示页', category: 'write' },
  deck_build: { running: '正在合成完整 PPTX 文档', done: '已合成完整 PPTX 文档', category: 'write' },
  execute_slide_script: { running: '正在执行幻灯片绘制脚本', done: '已执行幻灯片绘制脚本', category: 'write' },
  generate_mindmap: { running: '正在绘制结构化思维导图', done: '已绘制思维导图', category: 'visual' },
  ppt_get_contract: { running: '正在读取 PPT 结构契约', done: '已读取 PPT 结构契约', category: 'plan' },
  draft_put_json: { running: '正在写入结构化页面草稿', done: '已写入结构化页面草稿', category: 'write' },
  ppt_register_plan: { running: '正在锁定大纲与设计规范', done: '已锁定大纲与设计规范', category: 'plan' },
  ppt_show_image_preview: { running: '正在推送视觉样张预览', done: '已推送视觉样张预览', category: 'visual' },
  ppt_review_image_preview: { running: '等待你确认视觉风格样张', done: '已收到风格样张确认', category: 'plan' },
  ppt_prepare_native_sample: { running: '正在制作可编辑样张页', done: '已制作可编辑样张页', category: 'write' },
  ppt_review_native_sample: { running: '正在处理可编辑样张', done: '已处理可编辑样张', category: 'plan' },
  ppt_create_draft: { running: '正在初始化 PPT 草稿', done: '已初始化 PPT 草稿', category: 'plan' },
  ppt_validate_scene: { running: '正在校验页面场景结构', done: '已通过场景结构校验', category: 'system' },
  ppt_measure_layout: { running: '正在测算文本与版式排版', done: '已完成版式测算', category: 'system' },
  ppt_compile_scene: { running: '正在编译原生幻灯片页面', done: '已编译原生幻灯片页面', category: 'write' },
  ppt_patch_scene: { running: '正在精准微调页面元素', done: '已微调页面元素', category: 'write' },
  ppt_render: { running: '正在渲染并检查页面效果', done: '已完成页面渲染检查', category: 'visual' },
  ppt_inspect: { running: '正在回读验证原生对象', done: '已完成原生对象回读', category: 'system' },
  ppt_check: { running: '正在执行全稿质量验收', done: '已完成全稿质量验收', category: 'system' },
  ppt_publish_draft: { running: '正在发布到演示画布', done: '已发布到演示画布', category: 'write' },
  ppt_finalize: { running: '正在签发成品就绪证明', done: '已签发成品就绪证明', category: 'system' },
  image2ppt_control: { running: '正在调度图片转可编辑 PPT', done: '已推进图片转可编辑 PPT', category: 'plan' },
  image2ppt_stage_page_proposal: { running: '正在绘制页面可编辑图形', done: '已提交页面可编辑组件', category: 'write' },
  image2ppt_read_page_image: { running: '正在核对原图与重建效果', done: '已完成页面图像核对', category: 'visual' },
  create_pptx: { running: '正在生成 PPT 文件', done: '已生成 PPT 文件', category: 'write' },

  read_pdf: { running: '正在读取 PDF 文档', done: '已读取 PDF 文档', category: 'read' },
  pdf_read: { running: '正在解析 PDF 页面文本', done: '已解析 PDF 页面文本', category: 'read' },
  read_pages: { running: '正在读取 PDF 指定页面', done: '已读取 PDF 指定页面', category: 'read' },
  read_annotations: { running: '正在读取 PDF 批注', done: '已读取 PDF 批注', category: 'read' },
  goto_page: { running: '正在跳转至指定页码', done: '已跳转至指定页码', category: 'read' },
  list_page_images: { running: '正在扫描页面内嵌图像', done: '已完成页面图像扫描', category: 'visual' },
  extract_pages: { running: '正在提取 PDF 页面', done: '已提取 PDF 页面', category: 'write' },
  merge_pages: { running: '正在合并 PDF 页面', done: '已合并 PDF 页面', category: 'write' },
  split_pages: { running: '正在拆分 PDF 页面', done: '已拆分 PDF 页面', category: 'write' },
  split_pdf: { running: '正在拆分 PDF 文档', done: '已拆分 PDF 文档', category: 'write' },
  replace_pages: { running: '正在替换 PDF 页面', done: '已替换 PDF 页面', category: 'write' },
  crop_pages: { running: '正在裁剪 PDF 页面边距', done: '已裁剪 PDF 页面', category: 'write' },
  markup_text: { running: '正在添加高亮与文本标注', done: '已添加文本标注', category: 'write' },
  set_page_size: { running: '正在调整页面尺寸', done: '已调整页面尺寸', category: 'write' },
  create_pdf: { running: '正在导出 PDF 文件', done: '已导出 PDF 文件', category: 'write' },
  create_document: { running: '正在创建新文档', done: '已创建新文档', category: 'write' },

  read: { running: '正在读取工作区文件', done: '已读取工作区文件', category: 'read' },
  write: { running: '正在写入工作区文件', done: '已写入工作区文件', category: 'write' },
  edit: { running: '正在修改文件', done: '已修改文件', category: 'write' },
  glob: { running: '正在查找文件', done: '已完成文件查找', category: 'search' },
  grep: { running: '正在检索文件内容', done: '已完成文件内容检索', category: 'search' },
  bash: { running: '正在执行终端命令', done: '已完成终端命令', category: 'system' },
  run_python: { running: '正在运行 Python', done: '已运行 Python', category: 'system' },
  exec_command: { running: '正在运行程序', done: '已运行程序', category: 'system' },
  pwsh: { running: '正在执行 PowerShell 脚本', done: '已完成 PowerShell 脚本', category: 'system' },
  run_cli: { running: '正在运行内置文档引擎命令', done: '已完成内置命令执行', category: 'system' },
  todo_write: { running: '正在更新任务进度清单', done: '已更新任务进度清单', category: 'plan' },
  spawn_teammate: { running: '正在创建子代理', done: '已创建子代理', category: 'agents' },
  send_message: { running: '正在向子代理发送任务', done: '已向子代理发送任务', category: 'agents' },
  list_agents: { running: '正在查看子代理', done: '已查看子代理', category: 'agents' },
  interrupt_agent: { running: '正在中断子代理', done: '已中断子代理', category: 'agents' },
  wait_agent: { running: '正在等待子代理', done: '已等待子代理', category: 'agents' },
}

function fallbackEntry(name: string): ToolLabelEntry {
  if (/^mcp_/.test(name)) {
    return { running: '正在调用外部扩展工具', done: '已调用外部扩展工具', category: 'system' }
  }
  if (/^(?:slides?_|ppt_|deck_)/.test(name)) {
    return { running: '正在处理幻灯片页面', done: '已处理幻灯片页面', category: 'write' }
  }
  if (/^(?:sheet|cells|range|workbook)/.test(name) || /_cells$|_sheet/.test(name)) {
    return { running: '正在处理表格数据', done: '已处理表格数据', category: 'write' }
  }
  if (/^pdf_|pages?$/.test(name)) {
    return { running: '正在处理 PDF 页面', done: '已处理 PDF 页面', category: 'read' }
  }
  if (/^(?:docs?_|read_|edit_|insert_|replace_)/.test(name)) {
    return { running: '正在处理文档内容', done: '已处理文档内容', category: 'write' }
  }
  return { running: `正在执行 ${name}`, done: `已执行 ${name}`, category: 'system' }
}

function extractArgHint(toolName: string, rawArgs?: string): string | undefined {
  if (!rawArgs) return undefined
  const pickString = (key: string): string | undefined => {
    const match = new RegExp(`"${key}"\\s*:\\s*"([^"\\\\]{1,60})`).exec(rawArgs)
    return match?.[1]?.trim() || undefined
  }
  const pickNumber = (key: string): string | undefined => {
    const match = new RegExp(`"${key}"\\s*:\\s*(\\d+)`).exec(rawArgs)
    return match?.[1]
  }

  if (toolName === 'image2ppt_control' || toolName === 'image2ppt_stage_page_proposal') {
    const action = pickString('action')
    const pageId = pickString('pageId')
    const partId = pickString('partId')
    const actionZh: Record<string, string> = {
      prepare: '准备重建任务',
      assign: '分派整页重建',
      collaborate: '启动页内协同分片',
      stage_part: '绘制并推送局部图元',
      assemble_manifest: '拼接整页元素',
      build: '构建单页可编辑图形',
      complete_page: '核验并入账单页',
      record: '登记已完成页面',
      finalize: '生成完整可编辑稿',
      final_review: '执行终稿视觉复核',
      publish: '发布最终成果',
    }
    const parts = [action ? (actionZh[action] ?? action) : undefined, pageId, partId].filter(Boolean)
    if (parts.length > 0) return parts.join(' · ')
  }

  if (toolName === 'slides_capture_annotated_page') {
    const idx = pickNumber('slideIndex')
    const slideId = pickString('slideId')
    if (idx !== undefined) return `第 ${Number(idx) + 1} 页`
    if (slideId) return slideId
  }

  const sheet = pickString('sheet') ?? pickString('sheetName')
  const range = pickString('range') ?? pickString('cell')
  if (sheet && range) return `${sheet}!${range}`
  if (range) return range
  if (sheet) return sheet

  const page = pickNumber('page') ?? pickNumber('pageNumber')
  if (page !== undefined) return `第 ${page} 页`
  const slideIdx = pickNumber('slideIndex')
  if (slideIdx !== undefined) return `第 ${Number(slideIdx) + 1} 页`

  if (/search|find/.test(toolName)) {
    const q = pickString('query') ?? pickString('pattern') ?? pickString('keyword')
    if (q) return `“${q}”`
  }

  if (toolName === 'read' || toolName === 'write' || toolName === 'edit' || toolName === 'read_image') {
    const p = extractToolFilePath(rawArgs) ?? pickString('file_path') ?? pickString('path')
    if (p) {
      const base = p.split(/[\\/]/).filter(Boolean).pop()
      if (base) return base
    }
  }

  if (
    toolName === 'apply_ops' ||
    toolName === 'apply_sheet_ops' ||
    toolName === 'apply_slide_ops' ||
    toolName === 'slides_apply_txn'
  ) {
    const opCount = (rawArgs.match(/"op"\s*:/g) ?? []).length
    if (opCount > 0) return `${opCount} 项操作`
  }

  if (toolName === 'skills_load') {
    const name = pickString('name') ?? pickString('skillId')
    if (name) return name
  }

  if (toolName === 'spawn_teammate' || toolName === 'subagent' || toolName === 'subagent_fork') {
    const label = pickString('name') ?? pickString('role') ?? pickString('description')
    if (label) return label
  }

  if (toolName === 'send_message') {
    const target = pickString('target') ?? pickString('agent_id') ?? pickString('recipient')
    if (target) return target
  }

  const title = pickString('title') ?? pickString('slideId') ?? pickString('pageId')
  if (title) return title
  return undefined
}

export function extractToolFilePath(rawArgs?: string): string | undefined {
  if (!rawArgs) return undefined
  try {
    const args = JSON.parse(rawArgs)
    for (const key of ['file_path','filePath','path','documentPath','targetPath']) if (typeof args?.[key] === 'string' && args[key].trim()) return args[key].trim()
  } catch { /* 流式参数可能尚未收齐，保留下方的有限匹配。 */ }
  for (const key of ['file_path', 'filePath', 'path', 'documentPath', 'targetPath']) {
    const match = new RegExp(`"${key}"\\s*:\\s*"([^"\\\\\\r\\n]{1,512})"`).exec(rawArgs)
    if (match?.[1]?.trim()) return match[1].trim()
  }
  return undefined
}

export function formatToolDisplay(input: {
  name: string
  running?: boolean | undefined
  isError?: boolean | undefined
  arguments?: string | undefined
  argumentsStreaming?: boolean | undefined
}): {
  label: string
  summary: string
  category: ToolStepCategory

  action: string

  detail?: string
} {
  const entry = TOOL_LABELS[input.name] ?? fallbackEntry(input.name)
  const active = Boolean(input.running || input.argumentsStreaming)
  const baseText = active ? entry.running : entry.done

  const hint = extractArgHint(input.name, input.arguments)
  const label = hint ? `${baseText}（${hint}）` : baseText
  const parts = { category: entry.category, ...(hint ? { detail: hint } : {}) }

  if (input.isError && input.name === 'ppt_review_native_sample')
    return { label: '处理可编辑样张失败', summary: '失败', action: '处理可编辑样张失败', ...parts }
  if (input.isError)
    return { label: `${baseText}失败`, summary: '失败', action: `${entry.done.replace(/^已/, '')}失败`, ...parts }
  if (input.argumentsStreaming) return { label, summary: '参数生成中', action: baseText, ...parts }
  if (input.running) return { label, summary: '执行中', action: baseText, ...parts }
  return { label, summary: '已完成', action: baseText, ...parts }
}
