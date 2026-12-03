# 验收、5 级自愈修复与真实完成状态

## 1. 先定义当前版本的检查范围

每页检查绑定内容/场景 hash、素材 hash、字体配置、编译器/renderer 版本和目标 revision。报告必须列出全部 slide ID，不能只记录前 20 页。共享主题、字体或资产改变时，使所有依赖页的相关结果失效；局部 patch 只使受影响页与真实跨页依赖失效。

统一使用 `VerificationStatus` 的 `passed/failed/not-run/unavailable/not-applicable`，每项 required 由宿主固定 policy 决定，不能由模型重新填写。没有视觉模型时仍运行渲染和确定性检查，视觉语义审查记 `not-run` 并附原因。直接原生模式（Route A）可按约定的确定性标准交付并披露范围；用户要求样张高保真而关键视觉检查不可执行时，不得宣称达到该目标。

## 2. 每页逐项检查

| 类别 | 通过条件 |
|---|---|
| 计划与内容 | 精确 N 页；必需文字、数字、单位、来源和限定语全部覆盖 |
| 场景 | schema 合法、ID 唯一、坐标有限、资源存在、引用闭合 |
| 几何与留白 | 真实文字测量通过，无 `off_slide`、`out_of_bounds`、`text_overflow`、`text_overflow_width` 或非预期遮挡；保持 safe margin，并根据内容和实际渲染判断留白是否合理，不以固定比例代替视觉判断 |
| 对比度与字体 | 所有正文/卡片文本 WCAG 对比度 >= 4.5:1；`fontCheck` 与 `glyphCheck` 通过 |
| 原生对象 | 100% 必需语义对象符合其声明类型并可实际编辑 |
| 数据 | 原生 chart/table 的值、顺序、单位和缺失策略符合账本 |
| 关系 | 节点、边和方向正确，连接端点可追踪 |
| 备注 | 最终 deck 每页均含 **100–250 字**演讲备注与来源，稳定 `slideId` 1:1 对应正确 |
| 视觉 | 有能力时检查实际渲染；无能力时准确记录 `not-run` |

`ppt_check` 负责确定性检查；`ppt_inspect` 回读实际对象和 package/data；`ppt_read_notes` 回读全稿讲稿映射；`image_describe` 仅在具备视觉能力时提供视觉观察。

工具调用状态为 `completed` 仅说明调用完成。逐项读取 `ppt_measure_layout.fontCheck`、页面 findings 和 `ppt_check` 的 `status`、`requiredCheckIds`、`checks`、`unresolvedRequirementIds`。`ppt_render` 返回的 `checks` 也包含真实 QA 反馈，像素渲染成功不代表视觉审查通过。

## 3. 验证可编辑性而非数对象

建立必需语义对象清单，关联预期类型、真实对象 ID、检查结果与证据。普通标题、正文和手工注释须为可读取修改的 text/runs；table 须有可改单元格；chart 须有真实数据和编辑链；equation 须保留可编辑表达式；图片须独立可移动/裁剪/替换。

整页图片上加透明字、在页面外藏文本、原图下压重复文字、把图表画成柱形 shape，以及把图片切成碎块，均不通过。

## 4. 5 级自愈修复协议（每页上限 2 轮）

遇到可修复缺陷且现有预算允许时，严格按以下 **5 级优先级**执行修复（Route A 通过 `ppt_patch_scene` 或修正完整 Scene，每页上限 **2 轮**）：

1. **Level 1 — 越界与安全边距（`off_slide` / `out_of_bounds` / margin）**：将越界元素收回到安全区内（`x >= marginPt`, `x + width <= canvas.width - marginPt`, `y >= 28`, `y + height <= canvas.height - 24`）。
2. **Level 2 — 文本溢出与换行（`text_overflow` / `text_overflow_width`）**：优先精简冗余修饰语（不删账本限定语）或将细节移入演讲备注；其次扩大文本框宽高或改用更合适的 `layoutVariant`；最后才在允许字阶内微调字号。
3. **Level 3 — 元素重叠与遮挡（`overlap`）**：按阅读流重新分配各元素 `box` 坐标与垂直间距（卡片/块之间保留 >= 12–16 pt 间隙）。装饰背景或有意叠放应结合实际页面判断，不得仅凭 `intentionalOverlapPairs` 声明绕过宿主检查。
4. **Level 4 — 对比度与字形缺漏（WCAG < 4.5:1 / `glyph-coverage`）**：调深浅底文字或调浅暗底文字至 >= 4.5:1；依据 `ppt_measure_layout` / `ppt_render` 返回的已验证 `replacementFamily` 切换字体并重新全页测量。
5. **Level 5 — 语义对象与演讲备注完整度（`requested-native-objects` / `notes`）**：补齐缺失的原生表格/图表/连接线/公式或缺失/过短的演讲备注（100–250 字），再用 `ppt_read_notes` 核验。

使用 `ppt_patch_scene` 前，读取 `ppt_get_contract` 的 `scene-patch` 契约，以 `draft_put_json` 保存 `neuprose-scene-patch/1.0` 和完整 `SceneSlide[]`（`slides` ID 与 `targetSlideIds` 一致）。先用 `ppt_measure_layout` 传入同一 `draftId`、当前 `expectedDraftRevision`、`patchResourceId` 和 `targetSlideIds` 测量未提交候选；仅在尚未首次编译时额外传入原完整 Scene 的 `baseSceneResourceId`。逐页查看 findings，使用 `sceneElementRefs` 定位重叠两端的 Scene 元素；修正非预期重叠或溢出后重新保存补丁、重新测量。该预检不修改草稿或消耗修复轮次，也不等于像素渲染或视觉审查通过；revision 变化时从当前草稿重新构造候选。然后用同一补丁和 revision 调用 `ppt_patch_scene`。成功的补丁已由宿主合并、验证并编译目标页面；使用返回的合并后 `sceneResourceId` 调用 `ppt_measure_layout`，再按返回的 revision 执行 `ppt_render` 和 `ppt_check`。`patchResourceId` 指向的只是差量封装，不能作为 `ppt_validate_scene` 或 `ppt_measure_layout` 的 `sceneResourceId`。首轮只补丁编译了部分页面时，仍需用合并后的 `sceneResourceId` 编译尚未编译的页面；不要为了生成新 revision 而重复编译未改变的 Scene。若改用完整 Scene 修复，应对修复后的完整资源先验证、测量、编译，再渲染和检查。

默认每页允许 **2 轮**自动修复（由宿主 `maxRepairRounds` 配置）。初次生成、编译前的 schema 纠错和无变更重试不计入已完成的 QA 修复轮次；失败证明不得用于 `ppt_finalize`。预算耗尽时保留当前草稿与具体缺陷，如实报告 `partial`。

视觉精修还有独立的前后比较预算：同一问题的一个比较轮次最多比较 2 次，原始截图和问题由宿主持有。只有当前修订版通过视觉审查，并经真实前后比较确认原问题改善，才算完成该轮。完成后若页面在更新的 revision 再次变化，宿主会保留原基线并开启新的比较轮次；连续未改善、审查不可用或比较未通过时，不会自动重置次数。比较预算耗尽时保留草稿并说明情况，不要声称已精修通过。

## 5. 发布门禁、取消与最终交付

新稿经页级检查可先由 `ppt_publish_draft` 显示预览，全稿 `ppt_check(scope="deck")` 全部通过后调用 `ppt_finalize`；已有稿先 `ppt_finalize` 再 `ppt_publish_draft`。

用户要求交付文件时，在 `publish-save` 阶段调用 `office_save` 保存指定权威 revision，随后必须对 `layer="saved-file"` 执行 `ppt_inspect`（核对页数/顺序、原生对象、media/relationships、图表数据）和 `ppt_read_notes`（核对每页讲稿完整对应）。保存 R 期间若用户改到 R+1，如实报告 R 已保存且存在未保存新修改。

报告实际路线（Route A / Route B）、降级原因（如有）、已保存产物、N 页中通过/失败精确数量、未执行检查和具体限制。
