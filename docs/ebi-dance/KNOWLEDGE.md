# ebi-dance 现场知识库(KNOWLEDGE)

办公 PC 上实跑时撞到的边界情况(edge case),一条一条记下来。**写新 workflow
之前先读这一页**——人也好、agent 也好,这些坑不用再踩一遍。

每一条都有同样的五栏:

- **症状**:现场看到了什么(原文日志、面板上的字)
- **原因**:查下来是为什么(没查清就写「未确认」,不要编)
- **现在的对策**:落在哪个 step / profile / workflow 里(给文件名,能点过去)
- **写新 workflow 时**:照这条该怎么写
- **来源**:哪天、哪个 job、哪个分支或 PR

---

## 0. 写新 workflow 的检查清单(从下面各条归纳)

1. 找窗口的 step:每个页面**单独一个浏览器窗口**,而且这个页面是该窗口的当前标签页(K-01)。
2. 写 Excel 的 step:`onError.byFailure` 给 `write_failed` / `save_failed` 加 `retry`(K-02)。
   不幂等的 step(`excel.insert_pictures`、`excel.copy_picture`)**不要**自动重试:重试会多贴一张图。
3. 从别人的成果物里**复制**来的东西,不只核对位置,还要核对**内容**:能读文字就读文字,只能看图就 OCR(K-03、K-04)。
4. 人工关卡(`human.gate`):要看的点放进 profile 的 `checklist`;自动检查有异议时用 `alert` 画成红字;**不要**因为自动检查有异议就停下(K-03)。
5. 写共享文件(检查表等):**先只看**(`checkOnly`),等人确认之后再写;按 key 判断是否已存在,保证幂等,手工补过的行不会写成两份(K-14)。
6. 对外发送的东西(邮件、Teams):工具只做到**草稿 / 剪贴板**,发送永远由人来按(K-15)。
7. 关卡的自动结论和人的回答**并排存下来**(`capture/<job>/gate.json`),这是第 9 节「从人的回答里长出规则」的原料。
8. **默认行为先问操作员的偏好**(Enter 的含义、对不上时停不停、重试几次、旧 run 怎么处理、数字容差),并告诉他在哪里改。问法见 `INTERVIEW.md` 的 6.5。不问,操作员就以为「程序只能这样」(K-05、K-06、K-10 都是跑过之后才说出来的偏好)。
9. 把「页面上的一行」和「这本」对上的东西,如果只有一个(GFIX 受信是开始时刻),它要来自**当天现场的话**(Teams「実施します」),不是计划表;计划表的时刻只当默认值,面板上写清它可能是计划(K-21)。
10. 人工回答在 `-Resume` 时**重新问**,不要从 ledger 重放:回答错了正是要恢复的原因(K-18)。
11. 往证迹簿里写标签、涂色、画框的 step:标签从来源推、不写死;涂色前确认这一行有字;多组的每一组都要写(K-36 ～ K-41)。交付前跑 `tools/review/check_book.py`(第 5 节)。
12. 截图要「和某本证迹一样」时,排法也从那本证迹里量,不只量尺寸;窗口大小、位置没人要求就不动;存盘后从 xlsx 里确认图的像素数(K-56、K-57)。外观要求说不清时先要一张现成的图,不要一轮轮试;样本挑过了审的,读回带 mock 图,先问截止日:快到了就只用代码收素材、排版人做(K-58)。
13. 每一段都要能**从人手做的结果接着做**:输入是「文件夹 + 命名约定」,工具收的和人手放的走同一个入口;先交最省人力的那一段(通常是最后的组装),读回只留承重问题(K-59)。

---

## 1. 窗口与浏览器

### K-01 窗口标题 = 当前激活标签页的标题
- **症状**:`setup/jk screen.find_window not_found: no window title contains "data/report [Jenkins]"`,按 `r` 又找到了(10/15)。
- **原因**:Edge 窗口的标题就是当前激活标签页的标题。那一刻激活的是别的标签页,或者页面还在加载,标题还是 URL。
- **现在的对策**:`kernel/Gate.ps1` 的 `Get-EbiFailureHints` 在 FAILED 面板上给出提示;`not_found` 是临时性(transient)失败,所以 Enter = `r`。标题相同的窗口有好几个时,`screen.find_window` 用最前面那个,并发 `several_windows` 警告。
- **写新 workflow 时**:PREPARE 面板里写明「另开一个普通窗口」;找窗口用的标题片段要选页面加载完以后才会出现的那一段。
- **来源**:10/15 R/S track。

### K-02 用户在 Excel 里点击 → `0x800AC472`
- **症状**:`excel.write_lines write_failed: HRESULT からの例外:0x800AC472`;按 `r` 又成功了(10/15)。
- **原因**:`0x800AC472`(VBA_E_IGNORE)是 Excel 在说「我正忙,这次调用不接」。工具正通过 COM 写入的时候,有人切到 Excel、点了单元格(或者正处于编辑状态、开着对话框),下一次调用就会被拒。
- **现在的对策**:evidence / deliver 两段对 `write_failed` 自动退避重试(1.5 s 起,翻倍,4 次);写入前 `Show-EbiExcelAt` 把 Excel 拉到前台,并滚动到正在写的那一行(`kernel/Excel.ps1`),**看可以,别点**;两步之间按 `q` / Esc 会弹出 STOP? 面板。
- **写新 workflow 时**:同上面清单第 2 条。不要假设操作员会盯着控制台看。
- **来源**:10/15 RJODWDB6 evidence。

### K-03 证迹里复制来的「第 1 张图」是别的 job 的
- **症状**:GFIX受信結果 B3 的 Excel 快照是另一个 job 那一行的(操作员 10/15 报告)。
- **原因**:GIFT 侧贴图的人贴错了行;工具只按「第 1 张」取图,不看内容。
- **现在的对策**:`excel.copy_picture savePng` 把图导出成 PNG → `screen.ocr` → `verify.find_token`,确认最后一列「ジョブ」= 这一行的 J 名(`item.JOB`)。读到别的名字时 ng,差一个字符时 unknown,两种都在 GATE 上**画红**,但不停下来。
- **写新 workflow 时**:复制别人的图之前先问一句「这张图上该有什么字」,有就加一道 OCR 检查。OCR 会把 O/0、I/1、S/5、B/8 认混,`verify.find_token` 已经做了折叠处理。
- **来源**:10/15 反馈第 9 条。

### K-04 Ctrl+G 编了组的图不算「图片」
- **症状**:还没有实际发生;是推测出来的风险。
- **原因**:`Get-EbiPictureShapes` 只数 msoPicture(13 / 11),编组(msoGroup 6)不算在里面,于是「第 1 张」变成了组后面那张。
- **现在的对策**:`excel.copy_picture` 发现源工作表里取图位置及其上方有编组时,出 `group_shape` 警告,GATE 上也有红字。
- **写新 workflow 时**:按序号取图的地方,一律带上这个检查。
- **来源**:10/15 讨论。

---

## 2. 运行、恢复、交互

### K-05 恢复前几天的 run,会按 job 名重放
- **症状**:10/15 运行 evidence 时,面板问要不要恢复 10/14 的 run;选了 `r` 之后,新 job 照常跑完了。
- **原因**:ledger 的 key 是「job 名 | step id」,**不包含日期**。如果同一个 job 换了日期又出现,而旧 run 里它已经 ok,恢复旧 run 时它的 step 会被当成「已完成」直接重放,证迹并不会生成。
- **现在的对策**:UNFINISHED RUN 面板默认 `n`(新开一次 run),别的日期开始的 run 画红,并标注 `<- another day`。
- **待办**:ledger key 加上行的日期,见 `docs/TODO.md`。操作员 10/15 表示现在这样(提示 + 默认 `n`)就可以,但要讲清楚:这是一个可以选的默认值。
- **来源**:10/15 反馈第 5 条。

### K-06 FAILED 面板上 Enter 的含义
- **症状**:`not an option: ""`;操作员以为 Enter 就是 `r`。
- **现在的对策**:临时性失败(窗口还没出来、Excel 忙)Enter = `r`;其余失败(没有 track.json 之类)Enter = `s`。面板上的 `hint:` 行写着常见原因和下一步该怎么做(`Get-EbiFailureHints`)。
- **写新 workflow 时**:step 的 manifest 里认真标好 `transient`,它同时决定了重试策略和 Enter 的含义。
- **来源**:10/14、10/15。

### K-07 ebi.local.json 写坏了,或者存成了 ANSI
- **症状**:`no operator.owner set`,当天所有人的 job 都进了清单(10/15 plan 多出 7 行)。
- **原因**:`{ "operator": { "owner": "厳" } }` 被当成一个**值**塞进了顶层对象里,应该是 `"operator": { "owner": "厳" },` 这样作为顶层的一个键。另外,记事本按「ANSI」保存时文件是 CP932。
- **现在的对策**:CP932 照常能读,但会警告;owner 为空时,plan 会说明「不过滤」。
- **写新 workflow 时**:按人过滤的值放在 `operator.*`,workflow 开头要把「没有设置」的情况**说出来**。
- **来源**:10/15 反馈第 2 条。

### K-08 当天计划临时改了,只跑其中几个
- **症状**:预定表从 8 个 job 改成 4 个,你只负责其中 2 个(10/15)。
- **现在的对策**:`-Only k1,k2`(逗号分隔,W名)。plan 照常跑,多进来的行就留着;以后换了日期再出现时,`resetOnChange` 会自动清空。
- **来源**:10/15。

### K-18 `r`(恢复)把错的回答也重放了
- **症状**:10/20 MJODWSPQ 第一次 track 用作业清单的 11:30(mapping 的计划)找 GoAnywhere,11:28～11:43 没有行 → `timeout`。按 `r` 恢复后,PASTE 被「replayed from the ledger」,又用 11:30,同样失败;只有 `d`(放弃)+ 新开一次才能打 13:30。
- **原因**:ledger 把每个完成的 step 连同输出存下来,恢复时一律重放,`human.*` 的回答也不例外。
- **现在的对策**(v2.29.2):Runner 恢复时 `human.*` 的 step **重新问**(行上印 `answered before this resume: asked again`),别的完成的 step 照旧重放。
- **写新 workflow 时**:人工回答放在会出错的 step **前面**,恢复时就能改;对外已经做了的事(贴到 Teams 之类)在恢复时会再问一次,回 `Enter` / `s` 即可。
- **来源**:10/20 反馈第 4 条。

### K-19 PASTE 面板:贴整条消息、只打件数
- **症状**:10/20 把 Teams 消息整条打进 PASTE(`ジョブ:MJODWSPQを実施します。(送信予定:5件) 13:30`)→ `not understood`;只打时刻时剪贴板上没有消息,件数不知道,报 `4件(?)` 的 `count_disagree`。面板的说明也看不懂下一步该打什么。
- **现在的对策**(v2.29.2,`human.paste`):提示符上可以打(或贴):
  - `13:30` —— 开始 = 打的时刻(剪贴板上有这本的消息就顺便拿件数);
  - 消息本身,后面可带 `13:30` —— 只读 pattern 里有名字的部分(job、件数),其余(Teams 的「2 件の いいね! リアクション」这种行)不管;job 不是这本就拒绝并说出两个名字;
  - `5件 13:30` / `13:30 815件、46件` —— 件数和时刻手打;
  - 不带时刻 = 现在。面板改成一行一个答法,Enter 那行注明「作业清单上的时刻可能是计划」。
- **注意**:多行文字贴进控制台会被拆成好几次回答(第二行会变成下一个面板的回答)。整条消息最好**在 Teams 里 Ctrl+C,回到控制台按 Enter 或打时刻**——剪贴板这条路读多行没问题。
- **来源**:10/20 反馈第 1、5、6 条。

### K-20 手改的判定没有对应的文件
- **症状**:10/20 操作员在 gfixrecv.csv 里把 MJODWSPQ 的 track 手改成 ok,但 `capture\gfix\MJODWSPQ\track.json` 没有;logs 停在 FAILED(`file_not_found`),track 又说「not pending: track = ok」不肯再跑。
- **现在的对策**(v2.28.1):logs / evidence 读不到上一段的 sidecar 时,把上一段的列改回待做(空)、跳过这一行,并印出该跑的命令。菜单的 `c`(清掉判定)是手改 CSV 的正路;`m`(手动标 ok)只用在工具外面真的做完了的时候。
- **来源**:10/20。

---

### K-59 工具写好时,操作员已经手工做完了
- **症状**:10/26 JJODWDBx 稼働確認(003):主线 13:40 发出需求,雨会当天写好 `kadou.collect` / `kadou.evidence`(PR #201);这时操作员已经手工把 B / C 的证迹收齐。`kadou.evidence` 只认 `kadou.collect` 写的 `capture/kadou/<相関ID>/collect.json`,手工收的东西接不上,后半段也用不了。
- **原因**:需求多,散在现场(附件、参考资料、口头约定),几条消息说不完;当天又赶,操作员既没有余力等工具,也没有余力把要求一次讲清(操作员原话:「there's many requirement i can't tell in a few message and it's in a hurry」)。操作员什么时候饱和,事先看不出来——这是常态,不是这一次的意外。
- **现在的对策**:记在这里。kadou 两段之间的接口仍然是 collect.json(未改)。
- **写新 workflow 时**:
  1. 每一段都要能**从人手做的结果接着做**:输入定义成「文件夹 + 命名约定」(例:`capture/<flow>/<key>/` 下放 `joblog.log`、`jenkins.png`、`batch.png`),工具自己收的和人手放的走同一个入口;后一段不要只认前一段的私有记录。
  2. **先交最省人力的那一段**(通常是最后的组装:贴图、贴 log、涂色),再往前补采集;不要做完全链才交。
  3. 读回只留**承重问题**,一屏以内;其余带默认值直接做,让操作员事后改。
  4. 需求说不完时,要**原始材料**(参考资料、截图、附件),不要描述;材料雨会自己读。
  5. 操作员先手工做完是合法的结果,不是失败;工具的用处转到收尾(组装、自查)和下一次。
- **来源**:10/26 DETOUR-GFIX-003.0b.1;10/27 操作员复盘 → 说话的方式写成 `OPERATOR.md`(给操作员的永远是能直接粘贴的命令;先复述、等确认、再动手)。

## 3. 数据与对方系统

### K-09 0 字节的传输 → `box_not_placed`
- **症状**:`box_not_placed no ink found ... expected for a 0-byte transfer`。
- **原因**:清单没有行,自然没有「最后一行」可以画框。
- **现在的对策**:只出警告,不判失败。
- **来源**:10/14 CJODWDB6 / FJODWDB6,10/15 RJODWDB6。

### K-10 Teams 的件数比文件行数多(这是正常的)
- **症状**:10/15 RJODWDB6「送信予定:1件」→ 文件 0 行;SJODWDB6「127件」→ 126 行。两个都报了 `count_disagree`,但前后比较完全一致。
- **原因**:HOST 侧数件数时,会多算一条文件里没有的记录,所以大多差 1;如果连空行也被去掉了,就会差 2 行或更多(操作员 10/15 确认)。另一方面,文件里带表头时又会多出 1 行(10/13)。
- **现在的对策**:`verify.record_counts shortOk`(gfixRecv.track 的 `vars.countsShortOk = true`):行数**少于**件数算正常,不再报 warning,但回复文本里照样写成 `126件(127件)`,把差异标出来。行数比「件数 + 表头」**还多**的,仍然报 `count_disagree`。`-Var countsShortOk=false` 可以恢复成严格模式。
- **配对顺序**:件数不一定按文件到达的顺序写,见 K-55。
- **写新 workflow 时**:件数和行数「差几行算正常」是这份工作自己的规则,要先问操作员(清单第 8 条)。
- **来源**:10/15 track 日志 + 操作员说明。

### K-11 对方系统(OPEN 侧)异常终了
- **症状**:10/13 JJDSWM41,当天是人工通知的。
- **现在的对策**:GoAnywhere 的「解決済み」列(只有异常终了的行是 `No`)→ `verify.assert_each` → 后续步骤用 `when` 跳过 → `shareFail` 往 Teams 发「OPEN側で異常終了でした。」;后面几段 workflow 开头的 `flow.require` 把这一行挡掉。
- **来源**:PR #167。

### K-12 保存时弹出「文書分類/機密区分の登録」
- **现在的对策**:`dismissDialogs`(`excel.tidy`、`excel.append_row`)自动用 Esc 回答。
- **来源**:10/12。

### K-13 共享工作簿被别人打开着
- **现在的对策**:`excel.open` 的 `read_only` 会读 `~$` 锁文件,说出是谁在用;问一声,对方关了再 `r`。`excel.append_row` 遇到只读的工作簿,不会去写。
- **10/20 补**:证迹簿(上一本刚关)和 WBS 都出现过「只读、`~$` 也说不出是谁」,按 `r` 才过。操作员自己有个 `isWbsReady.bat`:每分钟用「读写 + 不共享」打开一次,打不开就读 `~$` 报出是谁,能开了再替人打开 WBS。现在把它做成了 step **`file.wait_unlocked`**(`modules/file/`):deliver 打开检查表、WBS 之前,evidence 打开每本证迹簿之前都先等它空出来(屏幕上每次印「被谁占着、几秒后再看」,`q` / `Esc` 停)。单独用:`ebi.ps1 run workflows\util.waitWbs.json -WorkDir <W> -Profile gfix-recv`(等 WBS 空了替你打开,和 .bat 一样)。
- **写新 workflow 时**:打开共享工作簿之前先放一个 `file.wait_unlocked`;它要在**本 run 自己**打开那个文件之前(自己开着也算被占)。
- **来源**:10/13;10/20 操作员的 `isWbsReady.bat`。

### K-16 WBS 的「计划开始」不等于「今天要做」
- **症状**:10/16 提前做了 10/20 的 CJODWSPQ、K/R/SJODWSPP,WBS 的 AF(最新計画 開始)还是 10/20 → 只看 AF 的 plan 在 10/20 会把做完的又拉进清单;DBC 几本 AF 是 10/15～10/19 却一直没做(等 HOST 修复),只看「AF = 今天」永远看不到它们;往日没做完的行又一直算 pending。
- **原因**:WBS 里计划(AF/AG)和实绩(AJ/AK)是两组列,实绩靠人手填、会晚填、会填错(10/16 把还在等的 K/LJODJDBC 填了 AJ)。
- **现在的对策**(v2.29.0):plan 读 AF/AG/AJ,分成 today / late / ahead / others / mapping / hold 候选集合(`table.day_sets`),AJ 有日期或作业清单全 ok 的只列在「done already」一行;操作员用 `human.pick` 选(回车 = 今天的)。作业清单加 `WORKDAY`(这一行是哪天的活)和 `hold`(保留),各段只拿今天的、不拿保留的;deliver 送完后把 AJ/AK 自动写回 WBS(只写空格子)。
- **10/20 补**:AJ 不能单独当「做完」:操作员早上开工前就给 M/SJODJSPQ 填了 AJ 10/20。现在「做完」以作业清单为准(最后一列 deliver ok);AJ 只在作业清单从没有这本、且日期早于今天时才当作做完,否则照样列出并注明 `WBS AJ MM/dd`。`plan -Only A,B` = 直接选这几本(以前 plan 不认 -Only,10/21 的和 WBS 担当写别人的那几本进不了清单)。
- **写新 workflow 时**:「今天做哪些」要分清计划和实绩两个来源,把「做完了」的信号写回原表,而不是只在工具里记;人手填的实绩只当参考。
- **来源**:10/19～10/20 WBS 实数据(DETOUR-GFIX-001.10)+ 操作员说明(DBC 全部在等;AJ 靠人手填)。

### K-34 GoAnywhere 的「更新」:直接找按钮自己的字
- **发生了什么**:10/23 track 在 CJODWAF1 上报 `wrong_page`:旧配方 Ctrl+F「詳細」→ Esc → Tab → Enter,数 Tab 的落点不稳,Enter 打到了别的控件,页面离开了「完了したジョブ」。
- **现在的对策**(v2.35.1,操作员 10/23):更新按钮本身带文字「更新」(title 和一个看不见的 span)。新的配方写法 `findenter:<文字>` = Ctrl+F、贴文字、**Enter**(保证搜索真的执行;页面上只有一处时停在原地 `1/1`)、Esc(焦点留在按钮上)。后面 `keys:{ENTER}` 就是点它。
- **注意**:Enter 在查找栏里是「下一个」。页面上有两处「更新」时会跳到第二处——只对页面上只出现一次的字用 `findenter:`。查找栏显示 `1/2` 时,在 ebi.local.json 里改回 `find:更新` 或旧的「詳細」配方。
- **写新 workflow 时**:要按一个按钮,先找它自己的字(按钮文字、title 常常也在页面文字里),不要从别的标签数 Tab。
- **来源**:10/23 track 的 FAILED 面板、操作员贴的按钮 HTML(`title="更新"`、`<span class="ui-button-text">更新</span>`)。

### K-35 开始时刻用错:拿到了别的 job 的文件
- **发生了什么**:10/23 QJODWWBV 的开始时刻记成 10:59:08(其实是 Teams 消息**复制**的时刻,job 是 10:15 跑的),SJODWWBV 记成 14:45:56(同样)。GoAnywhere 的列表上看不出是哪个 job,只按时间窗口(−2..+13 分)拿行:10:57–11:12 里正好有 RJODWCP2(11:00)的行,于是把 RJODWCP2 的 `F202610230024.csv` 下载进了 `DATA\GFIX\QJODWWBV`。拦住它的只有配对 GATE 的「行数不一样」,而那里 Enter 默认 = ok;后来又试了 10:21,把 RJODWWBV 的 3 行文件也下进来了。三个文件都留在交付文件夹里。
- **现在的对策**(v2.37.0):track 的两个 GATE 只按 Enter 不算 ok(要打 `o`);`t 10:15` = 时刻错了:刚下载的文件挪到 `capture\gfix\<W名>\set-aside\`,按 10:15 从开始时刻重来(`flow.redo`);`r` = 文件手工换好了,重新列、配对、比较。
- **还没做的**:面板上的时刻不醒目,一大段没对齐的字里很难找(操作员 10/23)。另立一件。
- **写新 workflow 时**:靠时间找行的地方,一定要有「时间错了 -> 换个时间重来」的出口,并且把错拿的文件挪走,不要留在会被交付的地方。
- **来源**:10/23 track 的运行记录。

### K-33 WBS 存盘时带着别人的筛选:最后几百行读不到
- **发生了什么**:10/23 plan 把 QJODWWBV、RJODWWBV 放进「今天」,同样是厳、AF = AG = 10/23 的 SJODWWBV 却报 `not in any set`。WBS 存盘时开着别人的筛选(送信 / リソース修正 / HOST / 竹村),全表只有 27 行看得见,最后一个看得见的是第 4243 行。`excel.read_rows` 用 Ctrl+↑(`End(xlUp)`)找最后一行,筛选下它停在最后一个**看得见**的行,所以 4243 行以下(SJODJWBV 在 4276)整个没读。
- **现在的对策**(v2.35.0):`excel.read_rows` 发现表上开着筛选,就一直读到筛选范围的最后一行(日志写 `has a filter on: read to row N`)。只读值,不动筛选。筛选范围是整列(超过 20 万行)时不读到底,给 warning。`excel.mark_rows` 在 10/21(v2.33.1)已经用 UsedRange 兜底过。
- **写新 workflow 时**:读别人的共享表,不能假定「看得见的 = 全部」。找最后一行不要只靠 Ctrl+↑。
- **来源**:10/23 操作员上传的 WBS(只在本地读过,没有进仓库)。

### K-17 GIFT 文件不在 DATA\GIFT 里
- **症状**:10/20 M/SJODJSPQ、QJODJSPP 跑 track 时 `DATA\GIFT\<J名>` 没有文件,track 建好空文件夹停下来等人放。
- **原因**:GIFT 侧文件要人手先从 Jenkins data/report 下载;它们和 GFIX 侧同一个页面、同样是 `F<yyyyMMdd><nnnn>` 的名字,名字里看不出是哪个 job,只能按 GIFT 运行的时刻找(操作员 10/16)。
- **现在的对策**(v2.29.0):plan 从 mapping.xlsx 带上 GIFT実行日(M)/ GIFT TIME(N);新的一段 `gfixRecv.gift` 在 track 之前检查文件夹,没有就读 Jenkins 一览,时刻 −2～+13 分钟里正好是该有的个数就直接下载,否则让人选(时刻窗口、那天按小时分组)。
- **还没做**:处理時間(BIX).xlsx 的开始/结束时刻当来源(更准),Teams「実施します」消息当来源。
- **来源**:10/20 操作员(余晖的 10/20 受信日指示)+ docs/TODO.md 10/16 的卡片。

- **10/26 反过来的情况**:`DATA\GIFT` 里**有**文件,但不是这一回的(K/LJODWAF1;L 的两份差了 7 小时)。以前 gift 只看「有没有」就判 ok。v2.38.0 起 `verify.file_window` 核对文件数、同一回(15 分钟内)、文件名里的日期、文件时刻(GIFT TIME −2..+60);不对就停,`n` 挪到 `set-aside-gift` 再去 Jenkins 找。那些文件是人复制进去的(时刻是 9/28、9/30 的原始时刻,工具的下载会是下载时刻);v2.38.0 起工具下载也保留服务器时刻。
### K-21 计划的时刻 ≠ 实际的时刻;开始时刻是唯一的对应关系
- **症状**:10/20 mapping 的 GFIX TIME(10:30～13:15,每 15 分钟一本)和当天实际顺序差很多:MJODWSPQ 计划 11:30,实际 13:30;操作员早上以为是 MJ/QJ/SJ,实际跑的是 LJ/MJ/SJ。GoAnywhere 上 JOD 的行是 10:15 / 10:30 / 10:45 / 11:01 / 13:15 / 13:30 / 13:45。
- **原因**:GoAnywhere 的行里**没有 job 名**(JOD 的项目名都是 `JOD_VER1_IF6000_FTP` / `_001_SSH`),Jenkins 的 `F<yyyyMMdd><nnnn>.csv` 名字里也没有;测试数据各本几乎一样(10/20 三本都是 356～358 bytes、4 件),前后比较对错 job 也可能「一致」。所以把行和这本对上的**只有开始时刻**——HOST 侧故意每本隔 15 分钟跑(操作员 10/20)。
- **现在的对策**:时刻窗口是开始 −2～+13 分钟,窗口里没有行就停(10/20 11:30 那次停得对,没有拿旁边的行凑);PASTE 面板上 Enter 那行注明作业清单的时刻可能是计划(K-19)。
- **写新 workflow 时**:开始时刻取 Teams「実施します」(复制下来或打它的时刻),不取计划表;两本挨得太近(< 15 分钟)时要人看一眼。
- **定了**(操作员 10/20):测试数据里**没有**能区分 job 的列,一切以开始时刻为准;不做按内容认 job。
- **来源**:10/20 实跑 + 操作员说明(反馈第 2、3 条)。

### K-22 GIFT / GFIX 文件夹在共享盘,不在工作文件夹
- **症状**:10/20 早上按「`<WorkDir>\DATA\GIFT\<J名>`」准备文件(云端给的说明写错了)。
- **原因**:`DATA\GIFT` / `DATA\GFIX` 是 `profile.paths.bix`(共享盘 `...\40.J4\08.BIX`)下面的,gift / track 都在那里找、往那里下载;`<J名>` 没有就找 `<W名>`(10/20 实际找到的是 `<W名>`)。
- **写新 workflow 时**:面板和手册里说路径时,用 workflow 实际用的那个模板(`{{profile.paths.bix}}/DATA/GIFT/{{item.JOB}}`),不要凭印象写。
- **来源**:10/20。

### K-23 谁的 job:以 WBS 为准,mapping 的担当列只作参考
- **症状**:mapping 的担当列写「げ/に」「に/げ」,读成了 QJ 的 GFIX 归操作员、LJ 的不归;实际当天操作员做的是 LJ / MJ / SJ,和 WBS 给的那一组一样。
- **含义**(操作员 10/20):「A/B」= 斜杠前是 GIFT 担当、后是 GFIX 担当;没有斜杠 = 两边都是这个人。
- **原因**:mapping 是操作员手填的,会漏填、填错、填到一半;WBS 才是分工的正本,当天的临时变更也先反映在 WBS。
- **现在的对策**:plan 的候选集合来自 WBS(K-16);mapping 的担当列不参与过滤,mapping 只补时刻和件数,而且那也只是计划(K-21)。
- **写新 workflow 时**:不要让手填的表成为某个判断的唯一来源;能从对方系统或正本表读的就读,手填的只当提示。操作员不喜欢填表(10/20 原话大意):少一张要填的表,比多一个检查更有用。
- **来源**:10/20。

### K-25 证迹图的 job 名检查:故意从严
- **症状**:10/20 evidence 三本都报 picture 1 不是这本(OCR 把 `JOD` 读成 `JOO`、`J` 读成 `I`),三张图其实都对,操作员都按了 ok。
- **决定**(操作员 10/20):**不放宽**。形近字表不加 D/O、J/I——真有贴错图的时候(以前出过),这一关要拦住;误报的代价是看一眼按 Enter,漏报的代价是把别人的图交出去。人眼最后拍板。
- **写新 workflow 时**:自动检查宁可多报,把结论交给人;误报多的话改提示文字(说清楚是「OCR 读成了 X」),不是改阈值。
- **来源**:10/20 反馈第 2 条。

### K-26 自检(菜单 `k`)
- **为什么**:10/20 一天里踩到的「表上是 ok 但文件没了」「GIFT 文件夹空了」「10/16 已交付但 gift 列一直空着,盘面一直说 gift 待做」「WBS 已经填了实绩、这里还挂着」,每一个都要人自己去发现。
- **现在的对策**:菜单 `k` 只看文件和作业清单(今天的行;往日的行早于某些 doneFile,一律清会误伤),不开 Excel,列出:verdict 是 ok 但它的 `doneFile` 不在(→ 清掉重跑)、空着但 `doneFile` 在(→ 标 ok)、gift 是 ok 而 track 还没做、`needFiles` 下一个文件都没有(→ 清掉 gift)、最后一段已 ok 而前面的列空着(→ 标 ok)。Enter = 全部按建议处理。`w` = 再只读打开 WBS(`gfixRecv.wbscheck.json`),对出「WBS 的 AK 已填、这里没做完」和「这里做完、WBS 的 AK 空着」两组,只报告不改。
- **写新 workflow 时**:每个 verdict 列给 `doneFile`,需要输入文件的列给 `needFiles`(`profiles/<p>/worklist.json`),自检就自动覆盖到它。
- **来源**:10/20 反馈第 4 条。

### K-27 review NG 后重跑:旧记录会把清掉的 ok「找回来」
- **发生了什么**:10/20 SJODWSPN 的 DF 图又被加瀬さん判 NG。操作员改了 CSV、重跑 track,再跑 evidence 时菜单弹「LOOKS DONE ALREADY: gate.json 10/19 写过」,默认 Enter = 标 ok,于是刚清掉的 evidence 被标回 ok、这次 run 什么都没做。旧的 gate.json 是 10/19 那张 NG 证迹的记录,track 已在 10/20 重跑过,它早就不算数了。
- **现在的对策**(v2.30.2):一段的 `doneFile` 如果比它**前面**某段的 `doneFile` 旧(track.json 比 gate.json 新),就当作过期:菜单不再提议标 ok;自检 `k` 对「ok 但过期」的行报 `stale` → 清掉重跑。手动点名的行(输入了名字)「LOOKS DONE」面板的 Enter 改为「重跑」。
- **同一次 run 顺带**:送信データ B3 是空的 JOD 证迹簿,G3 不再被写成空(`excel.write_cell keepIfEmpty`,warning `source_empty`,要手填);没有开始消息(用行上的时刻)时件数不再报 `count_disagree`。DF 的 END 图按键改回 End→PgUp→Down→Down(操作员 10/20 截图:00045–00061)。
- **写新 workflow 时**:重跑前一段 = 后面各段的记录都过期;靠各列的 `doneFile` 顺序自动判断,所以 `worklist.json` 里 verdict 列的顺序要和流程顺序一致。
- **来源**:10/20 SJODWSPN 重跑日志。

### K-28 DF 图的窗口高度是推算的:上段多出一行半
- **发生了什么**:10/20 重跑 SJODWSPN 后,加瀬さん:「下段だけ直してほしかったのですが上段が修正されております」。操作员手改成上段 00001–00016、下段 00045–00061;加瀬さん确认规则「１枚目の最後は送信データのマイナス１、２枚目の開始はプラス１から」。
- **原因**(10/21 操作员实测,MJODWDBC,宽 1133,每 2 px 截一张):DF 行距 18 px、数字高 13 px。**第 1 张**(Ctrl+Home):436–444 = 16 行 + 第 17 行的上沿,446–452 = 17 行,454–462 = 17 行 + 第 18 行,464 起 = 18 行 → 干净的 16 行只在约 430–434,所以 height = 432。原来的 458 显示 17 行 + 第 18 行的 6 px,就是被退回的那张上段。**END 张**(End→PgUp→Down→Down):永远比窗口能放的少一行(最后一行下面留一行空白):436–444 = 15,446–462 = 16,464–480 = 17 → heightEnd 476 是对的。10/19 用「476 减 18」推第 1 张,错在 476 的 17 行是 END 视图的数,同样高度的第 1 张能放 18 行。10/20 只改了 END 图的按键,但重跑会把两张图都重新截。
- **规则**(10/20 操作员截图 + 10/21 加瀬さん):DF 行号 = 送信データ行号 − 1,两张图都是。加瀬さん的「プラス１」是从 DF 这一侧说的(DF 00045 + 1 = 送信データ 000046),和「マイナス１」是同一条规则;若照字面读成「送信データ + 1」,下段就只剩 15 行,和 HOST 那张 17 件对不上。
- **现在的对策**(v2.30.3 fit + v2.30.5 height 432):`screen.launch_capture` 的 `fitStrip`——每张第 1 / END 图截完数一遍行号栏的墨迹行,不是 16 / 17 整行、或底下露出半行,就调窗口高度再截(远时一次一行,近时 6 px),最多 8 次;仍不对就留图并报 `fit_failed`。日志行写出实际行数和高度,下次把真值填回 layout.json。
- **还没做**:END 图的第一个**行号**是不是 N−16(墨迹只能数行数,分不出 00044–00060 和 00045–00061);送信データ里 HOST 图的行号 OCR(docs/TODO.md 那张卡)。
- **写新 workflow 时**:截图尺寸不要靠推算;截完从图本身验证它显示了什么。重跑只想改一张图时,另一张也会被重截——要么让它和上次一样,要么能只换一张。
- **来源**:10/21 加瀬さん邮件、操作员手改的证迹截图。

### K-29 下载完就不动了:为了数行数把整个文件解码
- **发生了什么**:10/21 QJODWDBC 的 track 印出 `downloaded ... F202610210002.csv (2243081 bytes)` 后一直不动,操作员只能 Ctrl+C(`Terminate batch job (Y/N)?`)。文件已经在 DATA\GFIX 里。
- **原因**:`file.download` 的 `countLines` 为了数行数,用 ConvertFrom-EbiMixedBytes 把整个文件解码。那个函数是给「UTF-8 里夹几个 SJIS 字」的日志用的:Shift_JIS 的 CSV 每一行都过不了 UTF-8,于是整个文件在 PowerShell 循环里一个字节一个字节地走(这边 pwsh 7 上 200 KB 要 6.8 秒,2.2 MB 在 PS 5.1 上是几分钟)。GIFT 侧的 `file.list` 也一样。
- **现在的对策**(v2.30.3):`Get-EbiByteLineCount` 直接数字节里的换行(LF),不解码;0x0A 不会出现在 UTF-8 / CP932 的多字节字符里,所以和原来数出的行数完全一样。2 MB 0.02 秒。
- **写新 workflow 时**:只要数字(行数、大小)就不要解码文本;要解码的话,数据文件用 ConvertFrom-EbiTextBytes(整份一种编码,一次 .NET 调用),ConvertFrom-EbiMixedBytes 只给日志用。
- **来源**:10/21 track 日志。

### K-30 HOST 图不总是 17 行:DF 图按送信データ的行号来截
- **发生了什么**:10/21 MJODWDBC 的送信データ,HOST 图是 19 行(000001–000019、005666–…),DF 图却是固定的 16 / 17 行(00001–00016、05668–…),范围对不上。
- **规则**(操作员 10/21):每组文件只有**开头一张、结尾一张** HOST 图,结尾那张**总是截到最后一行**;DF 行 = HOST 行 − 1。第三种情况:送信数据里有空行,受信时空行没了(DF 两边一样),HOST 的最后行号 − 1 就不等于文件行数——这种**不对齐**,照常截(开头 16 行、END 视图)。
- **现在的对策**(v2.31.0):evidence 打开证迹簿后,`excel.export_pictures` 导出送信データ的图 → `screen.read_line_numbers` 用 en-US OCR 读每行开头的行号(读不出就把图反色再读一次)→ `verify.df_ranges` 算每组 DF 第 1 张、END 张各要几行 → `screen.launch_capture` 用 track 留下的文件对重截 DF(track 的图行数已经对就不截)。读不出、对不上的组照常截,并在 gate 上标红。
- **v2.33.0 补**:10/21 SJODWDBC 的 HOST 图实际是 000001–000019 / 032431–032449,OCR 只读到 000002–000016 / 032432–032444(两头漏读,最后一行差 5),于是被判成「空行没了、不对齐」。现在:①行距用读到的行号做直线拟合(OCR 的字顶是整数像素,9.2 px 的行距被读成 9 或 10,20 行就差一整行);②两头 OCR 没读到的行,看**行号列的像素**:墨量和颜色跟已读的行一样(绿字)就算一行,碰到红色的 `****** TOP/BOTTOM OF DATA` 或空行就停。
- **10/23 补(AF1)**:FJODWAF1 的 CSV1 一行很宽,HOST 那边把同一屏**往右滚**着截了好几张,横着并排贴(A 列一组、第 272 列又一组,同一行开始;COLUMNS 000726… / 005216…)。行号都一样,导出后变成 1–19、1–19、1704–1722、1704–1722……,分组全乱(「3 HOST picture set(s) but 2 DF pair(s)」,三本 AF1 的 DF 都没对齐)。v2.36.1:`excel.export_pictures firstPerRow` —— 同一行开始的几张图只取最左边那张。
- **写新 workflow 时**:截图要和「对方的截图」对齐时,从对方的图里读范围,不要假定形状固定。OCR 读到的是「大部分」,边界那一两行常常漏——边界要用像素再确认。
- **来源**:10/21 MJODWDBC 证迹簿截图、操作员说明;SJODWDBC 的 HOST 图与 OCR 输出(capture\gfix\SJODWDBC\host\)。

### K-31 picture 1 的检查:比像素,不读字
- **发生了什么**:10/21 picture 1 的 OCR 检查每本都报「另一个 job」(MJODJDBC 读成 MJ00JOAC,KJODJWBV 读成 GAOMWAV),全是读错,gate 上的红字没有意义。
- **现在的对策**(v2.32.0,操作员 10/21):只比**ジョブ列**:GFIX受信結果 新贴的 1 枚目和 GIFT受信結果 的 1 枚目各导出一张,GIFT 那张缩放到同样高度,取同一位置的ジョブ列,比灰度差。差小 = 同一个 job;差大 = 红字;中间 = 请目视。阈值(8 / 25)是初值,gate.json 里有分数,跑几天后再定。
- **写新 workflow 时**:要确认「两张图是同一样东西」时,先想能不能直接比像素;OCR 只在必须读出文字时用。
- **来源**:10/21 MJODWDBC / KJODWWBV 的 gate。

### K-32 AF1 系列:一个 job 发两个 I/F(盯着)
- **发生了什么**:10/23 先做 10/28 的 CJODWAF1 / FJODWAF1 / MJODWAF1 之前,加瀬さん提醒:「AF1シリーズは 1ジョブで2つのI/F が送信されます。」
- **还不知道的**:两个 I/F 是不是各有一份受信文件、一个 IF_NO、一份 GFIX 日志;证迹簿里要不要两组图。工具现在按 **job** 走(作业清单一行 = 一个 job;一个 job 多个文件靠 `FileCount`,K-30 的「每组文件」)。如果两个 I/F 被当成「一个 job 两个文件」,GIFT 文件数、track 的件数、DF 的分组、日志的匹配都可能只对上一个。
- **今天要看的**:plan 的清单里 AF1 那几行的 FileCount;gift / track 拿到几个文件;日志找到几份;gate 上有没有「数目不对」。对不上就记下实际是几个 I/F、各叫什么,再定规则。
- **10/23 第一件**:FJODWAF1 两个文件(CSV1 / CSV2,STEP:MQFX0020 / MQFX0030)。GIFTデータvsGFIXデータ 只在第一组上面写了 B3 / G3,第二组(第 66 行)的相关ID 和 STEP 名是手补的。v2.36.0:`excel.label_sections` 按 送信データ 的第 k 个标签行,给第 k 组 DF 图上面一行写 B / G。
- **来源**:10/23 加瀬さん的话(操作员转述)。

### K-56 Excel 用 AddPicture 插入很宽的图,存盘后被缩到 24%;手贴的不缩
- **症状**:10/28 JIGPS8BS(`util.wideSnap.json`,mode both):在 Excel 外合成的 1 张 11181×1014 PNG,用 `Shapes.AddPicture`(-1 / -1,原尺寸)插入并保存后,xlsx 里存的是 **2679×243**(24%)。`verify.picture_pixels` 报 ng。同一次 run 里,每页 1906 px 的截图也是用 AddPicture 插入的,却保持 1:1(ok)。操作员手贴的 JJODWDBF / DBH / DBM 三本,合成图都是 11181 px 1:1,行尾的 ↓ 看得清。
- **原因**:未确认。可疑的有「ファイル内のイメージを圧縮しない」这个设置、保存时的默认解像度、AddPicture 对很宽的图有上限,但都没有做过对照(同一个 Excel 里,手贴和 AddPicture 各贴一次同一张图)。1906 px 的图不缩,说明不是所有 AddPicture 都会缩。
- **现在的对策**(v2.42.0):`util.wideSnap.json` 默认 `mode tiles`:每页截图分别插入,在 Excel 里排齐、编组(`excel.place_tiles`),不缩。合成 PNG 留在 `capture/`,要贴就手贴。存盘后 `verify.picture_pixels` 不开 Excel 直接读 xlsx:是不是还是 PNG、像素数是不是和截图一样、是不是 1:1 显示,对不上就在 GATE 上画红。
- **写新 workflow 时**:「插进去了」不等于「原样存下了」,要从**存好的文件**里确认像素数。宽度超过几千 px 的图,在原因查清之前不要用 AddPicture 插入。
- **可能错在哪**:只在一台办公 PC、一个 Excel 上见过一次;不知道 11181 和 1906 之间缩与不缩的分界在哪里;也可能是那次 run 的 Excel 设置和操作员手贴时不同。
- **来源**:10/28 office run 2 的 `pxPng` / `pxTiles` 结果;10/28 操作员上传的三本手贴版。

### K-57 横长截图(GFIXデータ):每屏都保留窗口外框,截到哪一栏由数据文件决定
- **症状**:10/28 做 GFIXデータ 的横长截图(sakura 往右一页一页翻)。第 1 版只给第 1 屏留了标题栏 / 菜单 / 工具栏,后几屏只截文字带,操作员:「now it only 1st one has it」。第 2 版每屏整张并排,还是不对。操作员贴了一张 J4 证迹的 Excel 截图之后才对上。窗口这边:先是按行数把窗口高度调小(操作员:「too high the window」之后,又说「don't set hight」),后来改成大小、位置都不动;`x 40` + 宽 1906 超出了 1920 的屏幕。
- **原因**:J4 的排法是:**每一屏都保留窗口外框**,第 2 屏起切掉左边的行号栏(约 30 px,图片裁剪 l≈1.5%),往左叠在前一屏上,标尺和文字刚好接上。最开始的请求里就附了这样的例子(sheet 1 和最后一张 sheet),agent(Claude)从里面量了几何尺寸,排法却用了自己想的。
- **实测的几何**(J4 的 1906×166 截图,sakura):文字从 x 30 开始,一栏 7 px,竖滚动条从 x 1888 开始,标尺 y 76,横滚动条 y 148,行高 14 px。往右翻一页**正好**是可见的 265 栏(1855 px),接缝处不重叠也不缺,所以不需要用图像去找接缝。每屏的起始栏从滚动条位置读(Win32 GetScrollInfo),读不到才看像素。
- **截到哪里**:由数据文件定,不由图定。`file.line_ends` 读改行(CRLF / LF / CR / 混合 / 没有)和最长一行的栏数(SJIS 双字节 / UTF-8 宽字符算 2 栏,Tab 展开),`needCols` = 最长栏数 + 2(最长的是最后一行、后面接 [EOF] 时 + 5)。截到的栏数 ≥ needCols 才算到行尾,否则 `not_at_line_end`。图只给人看(GATE)。10/28 JIGPS8BS:1 行、1513 栏、LF,6 屏,截到 1590 栏(需要 1515)。
- **现在的对策**(v2.42.0):`screen.stitch_scroll` 默认 `frame aligned`(J4 排法;`each` = 整屏并排,`first` = 只有第 1 屏带框);`width` / `height` 默认 0 = 窗口保持 sakura 上次记住的大小和位置。`excel.place_tiles` 用同样的排法在 Excel 里贴(CropLeft + 左移,编组)。只截图、手贴:`workflows/util.wideSnap.capture.json`。sakura 不在默认路径时,用 `-Var viewer=<路径>`。
- **写新 workflow 时**:要做成「和某本证迹一样」时,排法也从那本证迹里量(谁在上、裁了哪边、外框留没留),不只量尺寸。窗口大小、位置没人要求就不要动。
- **可能错在哪**:几何是从一台 PC 的 sakura 设置量出来的(字体、7 px 栏宽、行号栏宽度)。字体、显示倍率不同,或者文件行数多到行号栏变宽(未确认),这些数都会变,要用 `textLeft` / `charPx` 改。`frame aligned` 和「窗口不动」都是最后一次办公室实跑之后才改的,只用 J4 的真图在云端对照过。ISPF(送信データ)的横长截图还没做。
- **来源**:10/28 最初的请求(「like the one in sheet 1 and sheet last」「make sure it get to the end of the line. like CR or LF or both」);同日操作员:「i want keep outer window」「like pic 2, now it only 1st one has it」「make hight remember last time i open it. (don't set hight)」「not only keep the very line. but also keep window」;office run 1–3;PR Gen-work/ebidensu#220。

### K-24 deliver 写 WBS 实绩:日志说写了,WBS 里没有
- **症状**:10/20 deliver 印出 `wrote MJODJSPQ row 3854: AK=2026-10-20`(三本都是),`excel.close saved=True`;之后打开 WBS,AK 是空的。只写了 修正後実施 一行,结果まとめ 行、工数 AQ 都没写。
- **原因**:未确认。起初猜是保存时的「文書分類/機密区分の登録」对话框取消了保存;操作员说**不是**:WBS 早就登录过分类,不会再弹。操作员看到的是:关卡上按 Enter **之前** Excel 里就看不到写进去的值,怀疑当时 WBS 开着筛选(filter)。打开 WBS 时两次「只读」也说明当时有人(或别的 Excel 窗口)开着它。
- **现在的对策**(v2.29.3):
  - `excel.mark_rows` 写完把每个格子**读回来**,读回是空的就判 `write_failed`(还没保存,看一眼表再 `r`),不再只凭「写了」就往下走——下次再出现,日志会说是哪几格。
  - `excel.close` 保存后核对:有改动的工作簿,文件的更新时间必须变新,否则判 `save_failed`(工作簿留着,手动存或 `r`),不再说「saved」。
  - 保存时的 Esc:WBS 保存加上 `dismissDialogs`;另外 `excel.close` / `excel.tidy` / `excel.append_row` 没给 `dismissDialogs` 时用 profile 的 `layout.saveDialogs`(没有就用 `layout.evidence.saveDialogs`),以后哪个 workflow 忘写也不会漏(操作员 10/20:「加个 Esc 不会坏」)。旧的 VerifyTool 相位脚本(Mark / ReplaceEvidence / FillCheckSheet 等)的 `Save()` 不在这条线上,弹了对话框会停下等人,不会悄悄丢。
  - 写哪些行:B = 受信,G = **修正後実施 和 結果まとめ** 两行,P = 自己(`owner` / `owner←○○` / `○○→owner`,和 plan 同一条规则),别人的行不写。
  - 写什么:AJ = AK = 实绩日(问一次,Enter = 今天,也可以打 `10/21`),AQ = 实绩工数(Enter = 0.1,写成数字)。只写空格子,手填过的不动。
- **10/21 复盘(最可能的原因)**:当时打开 WBS 两次都是「只读」,而操作员自己的 Excel 里也开着 WBS。工具用**自己的 Excel 进程**又开了一份 → 只读副本:写进了那份副本(日志说 wrote),保存失败但旧版 `excel.close` 照样说 saved;操作员看的是自己窗口里的那份,所以按 Enter 前就看不到。v2.30.0 起这条路被堵住:`file.wait_unlocked` 先等文件没人开(显示 ~$ 里的名字,可能就是你自己),`excel.open` 打开成只读就判 `read_only` 不写;保存后核对文件时间。
- **v2.33.1 补**:WBS 开着筛选时,写进的行可能被藏起来——值在,只是看不到。`excel.mark_rows` 现在在 gate 的行后面标 `(hidden by a filter)` 并给 warning `rows_hidden`;找最后一行改用 UsedRange 兜底(Ctrl+↑ 在筛选状态下只停在最后一个**看得见**的行,下面被藏的 job 会变成「没有这一行」)。
- **10/22**:组长说 WBS 里担当只有操作员的那些行「坏了」。是不是工具弄的**还没确认**(没有看到坏成什么样)。工具可能弄坏的地方:①格子里有**公式**、算出来是空的,旧版当成空格子用值盖掉了公式;②日期写进「常规」格式的格子,显示成 46316 这样的数字。v2.34.0:有公式的格子不写;常规格子写日期时设 `yyyy/m/d`;**流程改成**:写好的格子涂**薄紫**给操作员看 → `Enter` 才**不保存地关掉**、重新打开、不涂色地写同样的值再保存;其他回答一律不保存关掉。确认用的颜色从不进共享文件。
- **10/23**:WBS 已经修好。但 WBS 的「最新計画」(AF / AG)被改回了旧版——有人手工改过两次,又回去了。工具**从不写** AF / AG(只写 AJ / AK / AQ),如果是工具弄的,只能是**整份文件**被一份旧的副本盖掉了(打开以后别人又存了新版、工具再存),是不是这样**还没确认**。v2.35.0:deliver 不再打开共享的 WBS;原来的步骤搬到 `gfixRecv.wbs.json`,只开 `-Var wbsPath` 指定的**本地副本**,先在办公室 PC 上测。要查清的:WBS 放在哪里(共享盘的普通文件,还是 Teams / SharePoint 同步的文件夹——后者文件不会被锁,`file.wait_unlocked` 看不出别人开着);AF / AG 是哪一天、改回到哪一天的值。
- **操作员这边能做的**:deliver 前**关掉自己 Excel 里的 WBS**(要保存的先保存);deliver 跑完按菜单 `w`(gfixRecv.wbscheck,只读)核对一遍 AK。
- **写新 workflow 时**:写共享表之后,要证明**文件**变了,不要只信 API 的返回值;写之前先说清楚写哪几行、哪几列(操作员 10/20:G、P、AJ、AK、AQ)。
- **来源**:10/20 deliver + 操作员贴的 WBS 行。

---

## 4. 交付(gfixRecv.deliver)

### K-14 检查表里已经有手工写的行
- **症状**:10/14 已经手工把 R/S 写进了 Check Sheet_J4(第 355、356 行)。
- **现在的对策**:`excel.append_row checkOnly` 先只看 F 列(レビュー対象)。已经有了 → 视为依赖已发:不建草稿、不提问,直接 deliver = ok。没有 → 建草稿 → 人按发送 → Enter → 这时才写入检查表。中途按 `s` 什么都不写。
- **来源**:10/15 反馈第 12-3 条。

### K-15 邮件模板里 job 名前面多了一个空格
- **症状**:正文里是 `J4検証資料(...)_ MJDSWM39.xlsx`,`_` 后面有一个空格。
- **原因**:模板 HTML 里 token 单独占一个 `<span>`,前面带了空格。
- **现在的对策**:`human.draft_mail trimBefore`(默认开)会删掉 `_` 或 `>` 和 token 之间的空格;操作员手里的 bat 也修好了。
- **来源**:10/15 反馈第 11 条。

---

## 5. 交付前自查(交给加瀬さん之前)

10/23 起,每天交付前把要交的 J4 证迹簿过一遍。清单是 Check Sheet_J4 的历史指摘 +
10/23 自查 14 本(3 轮)找到的错。能自动查的放进了 `tools/review/check_book.py`,
要看图的用 `tools/review/drawings.py render`(用法见 `tools/review/README.md`)。

### K-36 日志标签和实际的日志名对不上
- **症状**:10/23 RJODWWBV / SJODWWBV / RJODWDBC 的 GIFT受信結果 标签写成 `GIFTReceiverUnzip.log`(多一个 r);FJODWWBV 的 GFIX受信結果 写成 `GFIXReceive.log`,下面贴的却是 GFIXReceiverUnzip 那一段。
- **原因**:shell 和日志行里是 `GIFTReceiverUnzip`(有 r),日志**文件**叫 `GIFTReceiveUnzip.log`(没有 r);照着日志行抄标签就多了 r。zip 的 job 用 Unzip 日志,TXT 的 job 用 `GIFTReceive.log` / `GFIXReceive.log`,换 job 时标签没跟着换。加瀬さん 10/21 对 LJODWWBV 指摘过同一件事(「GFIXReceive.log→GIFTReceiveUnzip.log」)。
- **现在的对策**:`check_book.py` 从标签下面第一条 `...Receiver[Unzip] START` 推出应有的标签,不一致报 NG。GFIX 侧的标签由 profile 的 `receiveLogBySource` 按来源文件名决定;GIFT 侧是手贴的,要自己看。
- **写新 workflow 时**:标签从**来源**推(日志文件名、日志行),不要写死;一份证迹里同一种东西只能有一种写法。
- **来源**:10/23 自查 round 1 / 2 / 3。

### K-37 日志段的头尾:缺 START、混进下一次运行
- **症状**:10/23 RJODWCP2 GIFT受信結果 B253:END + 日期之后多了一行 `GIFTReceiver START JJPCRS1220260609145936820375`(下一次运行的开头)。CJODWAF1 GIFT受信結果:标签下面直接是日期行,第一个文件的 `GIFTReceiver START ...136696303` 那一行没有,对应的 END 在 B365。
- **原因**:手工从日志里框选复制,多选了一行 / 少选了一行。同一个相関ID的日志里一天有好几次运行,前后挨着。
- **规则**:一段 = 从 START 到 END + 日期行;AF1 这种一个 job 两个文件的,两次运行的 START / END 交错是正常的,但每个文件都要有 START 和 END。
- **现在的对策**:`check_book.py`:段首不是 START、END 没有对应的 START、START 没有 END、最后一个 END + 日期之后还有行,都报 NG。
- **10/26 补**:CJODWAF1 照 round 2 的结果补了 START,加瀬さん 仍判 NG「GIFTReceive.logのGIFTReceiver STARTが同一ファイル名となってます」——补的那行是**复制了已有的 START**,两行写成了同一个文件名。补 START 时文件名要取**它自己的 END 行**(或 Detail 页 RECVFILENAME)。`check_book.py` 现在对同名的两条 START 报 NG。
- **来源**:10/23 自查 round 1(RJODWCP2)、round 2(CJODWAF1)。参考 Check Sheet 10/07「208行目不要な行」。
- **10/27 补**:Q/SJODWAF1 的 GIFTReceive.log 同样缺一条 START,10/26 指出后 10/27 的版本里还在——GIFT受信結果 是以前手贴的,evidence 不重写它,所以每次重跑都不会自己好。v2.38.7 起 evidence 在 GATE 前读 GIFT受信結果 B 列(`verify.log_blocks`),END 没有 START / START 没有 END 就在 GATE 上**红字**,交付前就能看到。

### K-38 没有文字的格子留着黄色
- **症状**:10/23 RJODWCP2 GIFT受信結果 B255、QJODWWBV GIFT受信結果 B262 各有一格黄色,没有文字,压在 Jenkins 图下面(打开表看不到,删图或挪图就露出来)。
- **原因**:未确认。两本都在 Jenkins 图锚定的那一行附近,像是同一个步骤留下的(手工还是工具,没查)。
- **现在的对策**:`check_book.py` 报「黄色在空行上」。黄色涂到文字结尾、不要过长(Check Sheet 10/20「文字最後まで」、07/01「長すぎるのでAWセルくらいまで」)也一起查(WARN,约 3 字 / 列)。
- **写新 workflow 时**:涂色之前先确认这一行有字;贴图之前不要先涂底色。
- **来源**:10/23 自查 round 1 / 2。

### K-39 多组 DF:第二组的 STEP 名写错列
- **症状**:10/23 FJODWAF1 GIFTデータvsGFIXデータ 第二组的 `STEP:MQFX0030` 在 **C66**,MJODWAF1 在 **F66**(应在 G66,和第一组的 G3 一样);CJODWAF1 在 G68,是对的。
- **原因**:AF1 一个 job 两个文件(K-32),第二组的相关ID / STEP 名是手补的,补到了别的列。v2.36.0 的 `excel.label_sections` 会自动写 B / G,这几本是那之前的。
- **规则**(加瀬さん 10/13):每组 DF 图的上一行,B = 相关ID,G = 送信データ对应标签行的 STEP 名;送信データ没有 STEP 名(JOD 的 B3 空)就空着。
- **现在的对策**:`check_book.py` 按送信データ的第 k 个标签行对第 k 组:组数不一样、相关ID 不一样、STEP 名不在 G,都报 NG。
- **来源**:10/23 自查 round 2。

### K-40 红框在图上,但没压在要框的东西上
- **症状**:10/23 CJODWAF1 第二组 DF(CSV2,空文件)的「同一内容」红框浮在状态栏上方约两行的空白处。
- **原因**:未确认。这本第二组的标签在第 68 行(FJODWAF1 / MJODWAF1 是 66),DF 图被挤下去约 31 px,红框没跟着动——像是放好框之后插了行。
- **规则**:红框要压在它说明的东西上:GIFT 一览 = 这个 job 的那几行;Detail = RECVFILENAME;Jenkins = 这个文件那一行(两个文件就两行);DF = 最后一行的行号(= 送信データ红框行号 − 1)和「同一内容」;空文件只框「同一内容」。
- **现在的对策**:自动只能查「框在不在任何图上」;框落在图的哪一行要看 `drawings.py render` 的图。
- **GIFT 一览的框不在最下一行**:同一个相関ID的别的 job 在后面又发了(RJODWCP2、MJODWWBV、QJODWDBC),框的是这个 job 的那一行,对的。加瀬さん指摘过两次「処理ステータスへの赤枠は、最新のものだけ」,可能会问;想先堵住,就在 Detail 的 SENDFILENAME 也框上(一眼看出是这个 job)。
- **来源**:10/23 自查 round 1 / 2。

### K-41 比对结果是「相違」的,证迹里要有说明
- **症状**:10/23 RJODWCP2 的 DF 是「相違ファイル(53)」:GFIX 377 行、GIFT 324 行,GFIX 保留了空行、GIFT 没有(HOST 侧在查,10/23 决定先交证迹)。工作簿里没有任何说明,红框只在 GFIX 侧。
- **规则**(参考 Check Sheet 08/21「差異赤枠箇所に吹き出しで…」):有差异的比对,在 DF 图旁边用吹き出し写清差在哪里、为什么、谁在查;两侧最后一行都框上。
- **现在的对策**:操作员手加吹き出し。自动检查做不到(要读 DF 状态栏的字)。
- **来源**:10/23 自查 round 1。

### K-42 自查脚本:按单元格锚定算位置;哪些不算错
- **发生了什么**:10/23 自查时两次把对的红框看成错的:KJODWWBV 的 Jenkins 图、CJODWAF1 的 Jenkins 图。图形自己的 `<a:xfrm>` 是插行、改行高之前的旧值,图的实际位置比它低 112 px / 211 px,还被压扁了 3%;RJODWDBC / QJODWDBC 的图是 oneCellAnchor,没有 `<xdr:to>`。
- **对策**:`tools/review/drawings.py` 一律按 `<xdr:from>/<xdr:to>`(oneCell 用 `<xdr:from>` + `<xdr:ext>`)和行高算位置,图按锚定的大小贴。
- **不算错的**(10/23 一度误报,已撤回):B3 快照的ジョブ列是**正式环境**的作业名(`RJODJCP2`、`KJODJWBV`,W → J);相関ID `JJPCRS13`(10/21 带着它过了审);送信データ B3 空的 JOD 簿 G3 也空(K-27);QJODWWBV 的 DATA\GIFT 文件夹叫 `QJODJWBV`(操作员:不改)。
- **写新 workflow 时**:读别人摆好的图形,位置从锚定算;要判断「框得对不对」,先想清楚哪些是这个项目的正常写法,别把正常写法报成错。
- **来源**:10/23 自查。

### K-43 多组 DF 的顺序跟着文件名走,和送信データ反了
- **发生了什么**:10/26 K/LJODWAF1(一个 job 两个 I/F)。送信データ 上是 STEP ..20(有数据,678 件)在前、STEP ..30(空)在后;track 按文件名配对,空文件 `F…0006` 排在前面。evidence 把第 1 组 HOST 图的行号套到了空文件上,数据文件报「no HOST picture from 000001」,vs 表第 3 行放的是空的那组,和标签(B/G)也对不上;两组之间也没有空行。
- **现在的对策**(v2.38.1):`verify.df_ranges` 按送信データ上 HOST 图的顺序排 DF:每个 HOST 组拿行数对得上的文件(HOST 最后行号 − 1 = 文件行数,允许多 0..2 行);**读不出行号的 HOST 图 = 空数据**,拿 0 行的文件,不再报红字。排好的 pairs / shots 交给 `screen.launch_capture`(重拍和复用都按新顺序)。`excel.stack_plan` 的 `gapRows` = 2:两组之间空一行,再一行写第二组的标签。
- **只在有把握时换顺序**:每个有数据的文件都靠行数找到了自己的 HOST 组才换;HOST 图全读不出来时(10/26 SJODWAF1:三张都没读出行号,应该是 1-19 / 1634-1652,结果用了默认的 16 / 17 行)保持 track 的顺序,照旧报红字。为什么那三张读不出来**还没查**(要看 `capture\gfix\SJODWAF1\host\*.png`)。
- **写新 workflow 时**:多个文件的 job,顺序要以证迹表(送信データ)为准,不要以文件名或到达顺序为准。
- **10/27 补(U33 的红字多报)**:JJODWU33 三个文件,两组按行号对上、空文件那组拿到了它的空白图(只显示控制记录 000001 的那张),**所有组都已经摆好**,却还剩 1 张读不出行号的图,GATE 上画了红字「1 HOST picture(s) … could not be read」。那张多半是 HOST 画面右滚后的另一半(没有行号列;事后的本子里第 128 行的 Ctrl+G 组就是 左半 + 右半 两张图,运行时导出算成了 2 张——事后的副本只有 5 组,没法完全证实)。v2.38.10:每组都 `align` / `empty` 摆好了,剩下的读不出的图只写进 reason,不再画红;有组没摆好(`default`)时照旧画红(SJODWAF1 那种)。
- **来源**:10/26 evidence 的 GATE + 操作员。

### K-44 GFIX受信ログ 的顺序:跟着送信データ,不是跟着 GoAnywhere
- **症状**:10/26 加瀬さん 对 C/F/MJODWAF1 都判 NG「GFIX受信ログの添付順が違います」。三本都是 CSV2(C/M 是空文件 99 bytes,F 是 16 KB 的错误一览)那份 job log 在前、CSV1 在后;送信データ 上是 ..20(CSV1)在前。同天的 K/L/Q/SJODWAF1 也一样,只有 RJODWAF1 碰巧是对的。
- **原因**:evidence 按 logs.json 的 `jobLogs` 原样贴,那是 track 在 GoAnywhere 一览里找到 Receive 行的顺序(一览新的在上)。两个 I/F 几乎同时开始,哪个 job 号大不固定(R 的数据 job 号大,其他七本是空的那个大),所以 job 号、时刻都排不对。
- **规则**(加瀬さん 10/26):GFIX受信ログ 里 job log 的顺序 = 送信データ 的组顺序 = DF 的组顺序(K-43)。
- **现在的对策**(v2.38.2):evidence 先跑 `verify.df_ranges`(送信データ 的顺序),再贴 job log。多文件时读每份 job log 的 `Uploading ... (N bytes)`(`layout.evidence.jobLogUpload`):空文件只上传表头一行(99 bytes),所以第 n 小的上传配第 n 短的文件,job log 按 DF 的组顺序贴。大小或行数有相同的、个数对不上:保持原顺序(日志里写一行)。`check_book.py`:DF 里只有「同一内容」一个框的组 = 空文件,它的位置要和最小的上传对上,不对报 NG。
- **还没做**:GFIXReceive.log 的段(`file.extract_blocks`)仍按 job log 原来的顺序切;AF1 两个文件是交错写的一段(block_interleaved),这次没有被指摘。
- **写新 workflow 时**:一个 job 有几份东西(图、日志、文件)时,全部跟同一个顺序走,而且那个顺序要来自证迹表(送信データ),不要各自按到达顺序。
- **来源**:10/26 加瀬さん 对 10/23 AF1 三本的指摘;10/26 AF1 五本自查。

### K-45 GFIX受信ログ:Renaming 一行也涂黄
- **症状**:10/26 加瀬さん 对 C/F/MJODWAF1 都判 NG「Renamingが確認されてません」。job log 里有 `Renaming '.../1000004917996.tmp' to '.../JJPCRS12...'`,但黄色只涂了 uploaded 和 Command 两行。
- **原因**:GoAnywhere 的接收模块(module_t01 V2.0)在 put 之后加了 chmod / rename(先传成 `<job号>.tmp`,再改成相関ID的文件名)。10/08 的 job log 还没有这一步,highlight 的模式是照那时定的。
- **规则**(推断,操作员确认后改这里):每份 job log 的 uploaded / Renaming / Command 三行涂黄。
- **现在的对策**(v2.38.2):`layout.evidence.highlight.jobLog` 加 `INFO\s+Renaming '`(只涂 Renaming 那行,不涂「renamed successfully」);`check_book.py` 对没涂黄的 Renaming 行报 NG。
- **来源**:10/26 加瀬さん 对 10/23 AF1 三本的指摘。

### K-46 隔几天重跑 evidence:Jenkins 一览里文件已经不在最下面
- **症状**:10/26 为了改 10/23 FJODWAF1 的指摘重跑 evidence:`screen.list_rects not_found: F202610230027.csv is row 35 from the bottom, the picture has 30 text row(s)`,r 重试结果一样,只能 s。
- **原因**:Jenkins 截图固定在一览的最下面(Ctrl+End),只能拍到最后约 30 行;隔了三天,后面又多了 30 多个文件,10/23 的文件被挤出画面。
- **现在的对策**(v2.38.3,`gfixRecv.evidence` 0.9.2):`jkRects` 带 `allowAbove`,对象在画面上面时不再 not_found,而是 `above = true` + `anchor` = 页面顺序最上面的对象文件。之后只在 above 时跑(v2.38.6,0.9.5):`browser.find`(**一个 step 里**:Ctrl+F → Ctrl+A → Backspace **清空检索栏** → 贴 anchor → Enter;`readPage false`,不碰页面的全选)→ 重拍同一个 `jenkins.png` → Esc 关检索栏并 Ctrl+C 读回当たり(`send_keys copyAfter`)→ 蓝字行 + 橙色当たり行(ink `orange`,FF9632)+ 黄色的其他当たり(ink `yellow`)→ `list_rects` 用 `anchorName` / `anchorBands` 从当たり行往下数,`otherHits` 有黄色、`hitText` 读回的不是 anchor、橙色不止一处 → `wrong_hit` 停下 → `jkPic2`。当日的情况(above = false)和以前完全一样。
- **已确认**(10/26 实机截图):当たり颜色就是 (255,150,50),阈值 R>220、G 115～185、B<100 在文件名列抓到 14 行像素;当たり行的字变成黑色、蓝色没了 —— 由「把当たり行当一行插进去」处理。
- **v2.38.4 / v2.38.5 的错**(10/26 实机):Ctrl+F 打开时检索栏里还留着**上一次的检索词**;当时用 `browser.fill`(Ctrl+A → Ctrl+V,而且和 Ctrl+F 分成两个 step,中间又拉了一次前台),新词没贴进去或没触发新的检索,截图里亮着的是旧检索词的黄色 / 橙色,橙色那行被当成了对象,框错了行却「校验通过」。已有的 `Invoke-EbiFindText` 早就写着这条规则:**同样的文字贴在选中的同样文字上不会开始新的检索,要先清空**。现在改成上面的做法,并且三道检查(黄色、读回、橙色只有一处)任何一道不过都停下,不框。
- **未确认**:Esc 之后 Edge 是否把当たり留成选中状态(Ctrl+C 能读回);读不回时只给 warning `hit_unverified`,不停。检索栏在截图右上角,不压文件名列(x 460～600)。第一次在办公室重跑旧日时看一眼红框。
- **注意**:s 跳过这条之后,这本证迹簿在这次 run 里已经被改过一部分(GFIX受信ログ、GFIXReceive.log 已经重新写进去),但 Jenkins 图没换、后面的 DF / 标签没做。跳过的这本存没存要打开看一下。
- **来源**:10/26 操作员贴的 evidence 日志。

### K-47 失败面板上按 r,只重跑那一步 —— 读缓存的步骤怎么重试都一样
- **症状**:10/26 FJODWAF1 `jkRects2 not_found: no Ctrl+F highlight in the picture`,按了两次 r(attempt 3),三次结果一模一样。
- **原因**:r 只重跑失败的那一步。`screen.list_rects` 读的是前面 `jkShot2` 截好的图和 `jkText` 抓好的文字:图不重截,读几次都是同一张。重试真正需要的是**整个过程**(Ctrl+F → Enter → 截图 → 找行 → 框)再来一遍。
- **现在的对策**(v2.38.5,`gfixRecv.evidence` 0.9.4):workflow 的 step 调用可以写 `retryFrom`(WORKFLOW-SCHEMA §2):这一步失败时按 r,runner 回到那一步重新往下跑,面板上写「r: run again from "jkFind" (the steps in between too)」。`jkRects2` → `jkFind`(0.9.5 起;0.9.4 是 `jkFindBar`),`jkRects` → `jkF5`。
- **10/27 track 也一样**(v2.38.9,`gfixRecv.track` 0.9.1):JJODWAB1 在 HOST「正常終了」之前按了 Enter,GoAnywhere 上只有 Send 一行,`recv not_found`;r 了三次都是同一份 `gaText` 文字,页面没再刷新,只能 s 后重跑整个 track。`mine` / `recv` → `gaText`(刷新 GoAnywhere、重读、重截 goanywhere.png),`jkMine` → `jkText`(Jenkins F5,文件还没放进 report 时同样的情况)。
- **规则**:**读前面步骤产物(截图、页面文字、导出的图)的分析步骤,写 workflow 时就给它配 `retryFrom`,指向产生那份产物的步骤。** 只有失败原因在步骤自身(参数、计算)时,r 才该只重跑它自己。新写 workflow 时检查一遍:谁截的图、谁抓的文字,失败后重来是不是要从那里开始。
- **教训:重试的单位是「过程」(procedure),不是「步骤」**(v2.38.10):一个过程 = 一次取材(截图 / 抓页面文字 / 下载 / 导出图 / 人贴的消息)+ 读它的所有分析。分析因为「看到的东西」失败(`not_found`、`wrong_page`、`parse_error`、`no_date`……),重来就要从取材开始;只有 I/O 类失败(`write_failed`、`save_failed`)才在步骤内自动 retry。
- **现在 lint 会提醒**(`kernel/Lint.ps1`,WORKFLOW-SCHEMA §9):`each` 里一个步骤的 `with` 读到前面的取材(`effects = ui` 的步骤,或 `screen.capture_*` / `screen.launch_capture` / `screen.ocr` / `file.download` / `browser.download_each` / `excel.export_pictures`;中间隔几步也算,取材会传下去),它的 manifest 又能因内容失败,却没写 `retryFrom` → 警告「r would read the same capture -- add "retryFrom": "…"」。`table` / `flow` / `excel` / `progress` / `human` / `file` 组不查;`when` 只决定跑不跑,不算读。
- **10/27 全面检查后补上的**:`gfixRecv.track` 0.9.2:`win` / `wide` → `start`(贴的开始消息读不出时刻,重贴),`near` / `winAt` / `jkDay` → `gaText`,`dl` → `jkText`;`gfixRecv.gift` 0.2.1:`cand` / `dl` → `jkText`;`before.transferStatus.capture` 1.0.1:`assert` / `row` → `wait`,`crop` → `shot`。lint 在全部 workflow 上去掉 `retryFrom` 时报 14 处,补上后 0 处。
- **来源**:10/26 操作员:「retry this step, not only read the cache but retry this procedure」;10/27:「check all step which could be a procedure. then make the retry in procedure unit as a lesson」。

### K-48 重跑后 DF 图变高,第 2 组的标签挪了位置,旧标签留在图下面
- **症状**:10/26 重跑 R/SJODWAF1 的 evidence,DF 从 16/17 行重拍成 18/19 行,第 2 组标签从 B66/G66 写到了 B70/G70;上次写的 B66/G66(S 还有更早的 B65/G65)没人删,压在 DF 图下面。审查要求「第 2 组标签再往上一行不能残留旧版写的 B/G 标签」。
- **原因**:`excel.label_sections` 只写新位置,不知道上次写在哪。图(tag `df`)每次都删了重贴,标签单元格却不会跟着删。
- **现在的对策**(v2.38.6):写之前,在目标列(B / G)里、第一张图以下、不是任何一组标签行的格子,内容和送信データ的标签文字(相关ID / STEP 名)一样的,清掉(输出 `cleared`,日志一行)。别的文字、每组自己的标签行(包括手写的)、第 1 组的 B3/G3 都不动。
- **来源**:10/26 R/SJODWAF1 的 run 日志 + 主线的审查要点 1。
- **10/27 补**:F/K/R/S 四本都有残留(B65、B66、B71)。`check_book.py` 现在按位置点名:标签行的下一行没有图开始的,就报 NG「a label on no set's row」,不再只说「3 行标签对 2 组」。

### K-49 别的 job 的空文件当了 GIFT 侧;手贴新图后,旧图和红框留在下面
- **症状**:10/26 LJODWAF1 的 DF 第 2 组(空文件)GIFT 侧是 `F202609280003.csv`(KJODWAF1 的空文件),本该是 `...0005`。10/27 手工重截 DF 贴成「図 1」之后,工具原来的 `verifyPic_df_4` 还压在下面,「同一内容」的红框 `verifyMark_df_4_1` 还按旧图的位置摆着,没压在新图的「同一内容」上(K-40)。
- **原因**:① `DATA\GIFT\LJODWAF1` 里放进了别的 job 的空文件。空文件只有表头一行,和**任何**空文件比都是「同一内容」,track 的比较、DF 都看不出来。② 手贴的图比原图高,红框是工具按原图量的,不会跟着新图走;旧图不删就一直在下面。
- **现在的对策**(v2.38.7,`gfixRecv.evidence` 0.9.6):evidence 读 GIFT受信結果 的 GIFTReceive.log(`excel.read_rows` → `verify.log_blocks`):日志里 `file stored : [...]` 收到的文件名,要包含 DF 的 GIFT 侧文件名(track.json pairs 的 `leftName`),不包含就在 GATE 上红字「another job's file in the DATA folder?」。`check_book.py`:手贴的图盖住工具的 `verifyPic_*` 超过一半时报 NG「pasted over」——删掉旧图,把框放到新图上。
- **规则**:GIFT 侧文件以 GIFT 日志 / Detail 页的文件名为准,不以「比较结果一致」为准。手工换图时:**删旧图、重新放框**,或者把正确的文件放进 DATA 文件夹后重跑 evidence(工具会自己删旧图、按新图放框)。
- **来源**:10/26 审查(L 的 0003)、10/27 L 的手工修正版。


### K-50 GIFT 一览的红框框错行(复制别的本子的红框)
- **症状**:10/27 JJODWAB1:一览红框在第 9 行(11:00:41,1 件 / 99 bytes),Detail 页和 GIFTReceive.log 都是第 10 行(11:15:30,3 件 / 346 bytes)。JJODWU33:红框骑在第 8 行下半和第 9 行上半之间,3 个文件其实是第 7～9 行。10/26 KJODWAF1 也是一览红框框错行。
- **原因**:AB1 和 U33 用的是同一天(9/29)同一张一览画面,红框也在同一个位置(L44)——一本做好后复制到另一本,没按自己的行重新摆。一览和 Detail 都是图片,人眼核对容易漏。
- **规则**:一览两行一组(时刻行 + Msgid 行);Detail 页的 SENDDATETIMECHAR(例 `202609290215302760`)就在那一组的 Msgid 里(`A2009999A…0140` + `202609290215302760` + `0001`)。红框要盖住 **Detail 页对应的每一组的两行**,多个文件就是连着的几组。
- **现在的对策**(v2.38.8):`check_book.py` 用 OCR(Tesseract)读红框下面的 Msgid 和每张 Detail 的 SENDDATETIMECHAR,对不上报 NG「not on a boxed list row」;Detail 的 RECVFILENAME 不是日志里的 START 也报 NG。容许 OCR 读错 1 位。10/27 的 10 本上:AB1、U33 报出,其余不误报。
- **来源**:10/27 自查(AB1、U33)。

### K-51 画素比较、OCR 都不稳(没有专用的库时):要商量
- **症状**:10/27 AB1 / U35 / U36 的 `pic1Cmp` 判 DIFFERENT(分数 32～38),是误报:1 行的 job 不撮到 SNDFILE,`giftSnap` 不跑,GIFT受信結果 的 1 枚目还是 9/29 手贴的图(1037×63,今天工具撮的是 1042×69,筛选按钮的图标也不同),画素一比就差很多。
- **原因**:画素比较只在「同一台机器、同一个工具、同样缩放」撮的两张图之间可靠;手贴的图大小、边距、图标都会不一样。OCR 这边:Windows OCR 把 MS Gothic 的 9 读成 3(TimeDigitVerify)、行号读不出(K-43 SJODWAF1);Tesseract 只在云端装着(`tools/review/gift_list.py`),办公室没有。**两条路在没有专门的库 / 模型时都只能当提示,不能当判定。**
- **现在的对策**(v2.38.10):`gfixRecv.evidence` 0.9.7:1 行的 job 先拿 GIFT 侧现在的 1 枚目比一次(`preCmp`);不一样时 GATE 问「用今天撮的一览差し替える?」,**只有操作员打 o 才换**(`giftAsk` → `giftSnap2`,Enter 不算同意;无控制台 / DryRun 一律不换),换了之后 `pic1Cmp` 比的是新图。答案记进 gate.json(`giftPic1Replace`)。
- **TODO(要和操作员商量)**:画素 / OCR 检查要不要继续扩、扩到什么程度;是否在办公室装 Tesseract(或别的 OCR 库)、用 mock 页模板(docs/Parked-Ideas.md 的 D2 线)代替画素比较。docs/TODO.md 有一条。
- **来源**:10/27 审查 + 操作员:「a knowledge that said pixel compare not stable and ocr not stable without a library... we need to talk, as a todo. and change pic only in operator's permission」。

### K-52 重跑时没有开始消息,Teams 的返信少了件数
- **症状**:10/27 重跑 track 时,开始时刻用作业列表的 GFIX_TIME(Enter),剪贴板里没有 Teams 的开始消息,`sendCounts` / `recvCounts` 没有件数,返信文只有「受信しました」,没有「(受信データ:…件)」。
- **原因**:件数只在 `human.paste` 读到消息的那一次存在,没写回作业列表;开始时刻(GFIX_TIME)当初就写回了,件数没有。
- **现在的对策**(v2.38.10,`gfixRecv.track` 0.9.2):`human.paste` 多了 `defaultCounts` 输入和 `countsSource` 输出;第一次读到件数(消息里、或手打 `5件 13:30`)时 `saveCounts` 写进 gfixrecv.csv 的新列 `GFIX_COUNTS`;之后的重跑答案里没有件数,就用这一列的值(日志「counts … from the row」)。消息里有件数时以消息为准并覆盖。
- **规则**:人只说一次的事(开始时刻、件数、选过的文件),第一次就写回作业列表,重跑时从那里拿。
- **来源**:10/27 操作员:「把第一次读到的件数存下来 is a good idea」。


### K-53 修正时删错了图:DF 又变回别的 job 的空文件(L 第二次 NG)
- **症状**:10/27 加瀬さん 机上ﾚﾋﾞｭｰ NG:LJODWAF1「GIFTデータvsGFIXデータ STEP:MQFX0030 比較ファイルの相違」。第 2 组 DF 的 GIFT 侧是 `F202609280003.csv`(KJODWAF1 的空文件);GIFTReceive.log 存的是 `…0004` / `…0005`。10/26 已经指出过同一件事(K-49)。
- **原因**:三个版本对一下就清楚了——10/26 11:43 工具版:第 2 组是 `…0003`;10/26 17:55 手工修正版:新截的 DF(`…0005`)贴成「図 1」,压在工具的旧图 `verifyPic_df_4`(`…0003`)上面,两张都在 B67;10/27 10:38 交出去的版本:**删掉的是「図 1」(上面那张、对的),留下的是旧图**。两张都是空文件、都显示「同一内容」、红框位置也合得上,**只有标题栏的文件名不一样**,看图分不出来。
- **现在的对策**(v2.38.11):`tools/review/check_book.py` 新增 `df_files.py`:OCR 每张 DF 图的标题栏和 [1]/[2] 行,读出 GIFT / GFIX 两侧的 `F` + 12 位文件名,和 GIFT受信結果 / GFIX受信結果 上日志的 `file stored` 对照,不在里面就 NG(压在下面的图也查)。`…0003` 和 `…0005` 只差一位,所以不容许 OCR 读错;改为读三次(不同裁剪 / 倍率),任何一次读到日志里的名字就算对。上传过的 31 本:L 的三个版本都报出,其余不误报。
- **规则**:手工换图时,**先删旧图再贴新图**;同一个位置叠着两张图时,看标题栏的文件名决定删哪张。交付前跑 `check_book.py`。
- **10/28 补:文件夹改对了,evidence 还是用 0003**:evidence 不看 `DATA\GIFT`,用的是 10/26 track 写进 `capture\gfix\<job>\track.json` 的 `pairs`(当时文件夹里还有 0003),DF 图也复用 `dfShots` 里的旧图(行数一样就不重截)。操作员手改 track.json(`pairs` 的 left / leftName 改成 0005,`dfShots` 那一项改成 `null`)后重跑,一次通过。
- **v2.38.12 起 evidence 自己修**(`gfixRecv.evidence` 0.9.8):`verify.log_blocks` 发现 DF 比的文件不在 GIFT 日志的 `file stored` 里时,在同一个文件夹里找日志存的文件:扩展名相同、行数和这一组相同、没被别的组用的**只有一个**,就把组换成它,这一组的 DF 重截(shot = null),结束时 warning `pair_repaired`,gate.json 记 `pairRepaired`。找不到或不止一个就不动,照旧在 GATE 上画红。track.json 不改。
- **来源**:10/27 加瀬さん的审查 + 操作员:「but how... why???」;10/28:「there is but still use 003 why」「make evidence repair the pair itself」。


### K-54 原则:旧结果拿来用之前,先和现在对一下
- **这一周五次是同一件事**:K-47 按 r 读的是旧截图 / 旧页面文字;K-46 隔几天重跑,还以为文件在一览最下面;K-48 标签写在旧位置;K-53 叠在下面的旧 DF 图被留下;10/28 L 的 track.json 还是 10/26 的配对(文件夹早就改对了)。每一次都是**某个结果在别的时候、别的状态下做出来,后来被原样拿来用,中间没人问「现在还是这样吗」**。
- **规则**(10/28 和操作员一起定的):
  1. **结果要带上它依据的东西**(来源 / provenance):哪个文件、什么大小 / 时刻、哪一页、哪一行。没有这些,后来就没法对。
  2. **用之前对一下现状**,能自动对的自动对,最好用**独立的另一份证据**(10/28:GIFT 日志的 `file stored` 对 track.json 的配对)。
  3. 对得上 → 直接用;对不上但**答案只有一个** → 自动修,留记录(warning / gate.json);**答案不止一个或者找不到** → 才在 GATE 上问人,并且说清楚哪里对不上。
- **为什么不是「每次都再问一遍」**:问得越多,每一问越轻,人会养成按 Enter 的习惯(U33 的多余红字、AB1/U35/U36 的 DIFFERENT 误报都是这样)。10/27 L 的 GATE 上只有一条具体的红字,操作员才打了 n。**问要留给机器真的答不了的时候。**
- **可能错在哪**:如果旧结果平时很少过期,第 1、2 步就是在给每次 run 加成本;这一周集中重跑旧日,过期的机会比平时多。这一点还没有数据。
- **下一步**:docs/TODO.md「track.json 的文件指纹」——track 记下每个文件的大小和修改时刻,evidence 用之前重新列文件夹对一下。
- **来源**:10/28 操作员:「the lesson is: more check, when use old result, ask again. i think? how about you」+ 讨论。

### K-55 Teams 的件数顺序不是文件到达的顺序(JJODWU31)
- **症状**:10/28 JJODWU31「送信予定:48件、882件、9件、26件」,收到的 4 个文件按编号是 8 / 47 / 25 / 881 行。返信文变成 `8件(48件)、47件(882件)、25件(9件)、881件(26件)`:前两个被当成「少 40 行、少 835 行,正常(shortOk)」放过,后两个行数比件数多,报 `count_disagree`。操作员手改后发出。
- **原因**:`verify.record_counts` 按位置配对(第 1 个件数配第 1 个文件)。HOST 写件数的顺序和文件编号 / 到达顺序不一定一样;shortOk 对「少多少行」又没有上限,位置配错时前几个照样算对。
- **现在的对策**(v2.41.1):件数和文件一样多时,把每个件数配给最合得来的文件(一致 = 0,shortOk 下少 n 行 = n,其他 = 配不上),取整体最好的配法;和原来的位置配法一样好时保持原顺序。返信文仍按消息的顺序写:`47件(48件)、881件(882件)、8件(9件)、25件(26件)`。换过顺序时 log 里有一行 info,新输出 `fileOf` / `reordered`。文件超过 8 个、或者怎么配都配不上时,照旧按位置。
- **可能错在哪**:两个件数很接近时(例如 50、48 对 47、49),「最合得来」只是猜,两种读法都说得通;返信文里 `行数(件数)` 会照样标出来,要人看一眼。
- **来源**:10/28 track 日志 + 操作员:「seems like the message file number isn't get their pair. i sent with my hand fix」。

---

## 9. 从人的回答里长出规则(反馈闭环)

每次 GATE,自动检查的结论(`auto`)和人的回答(`person`:ok / ng / 备注)都会并排存进
`capture/<job>/gate.json`。攒上几天之后:

1. **自动是 ng、人是 ok** 的情况反复出现 → 自动检查太严了(比如 OCR 的折叠规则还不够)→ 改那个 step,把这次的样本加进测试。
2. **人用 `m <备注>` 反复写同一件事** → 把它加进 profile 的 `checklist`(只是多问一句,不用改代码)。
3. **checklist 的某一条每次都被人确认过** → 想办法把它变成自动检查,在 GATE 上画红。
4. 这些变化都在这一页里补一条 K-xx,写明「来源」。

**怎么贡献**:先发现症状,再追原因;对策写进 step 或 profile 之后,在这一页加上 K-xx(五栏都要有)。
没查清的写「未确认」,和代码改动放在同一个 PR 里。

### K-58 操作员说不清要什么样子时:先要一张现成的图,不要一轮轮给操作步骤
- **症状**:10/28 横长截图的排法(K-57)来回了三轮:agent(Claude)每次按自己的理解改一版,再给一整套「打开 shell → 粘贴 → 跑」的步骤,操作员在办公室跑一次,看了说不对,再来。最后操作员贴了一张 Excel 截图,一次就对了。操作员:「sorry for confusion like this.」之后:「if i dont know what i want. not say step by step procedure. you should ask me instead of repeat again and again. prove me wrong」。
- **原因**:「keep outer window」「like pic 2」这样的话,可以读成好几种排法。agent 挑了一种就动手,每次猜错的代价都是操作员在办公室跑一次。排法是「要什么样子」的问题,答案在操作员(和 J4 证迹)那里,跑多少次都跑不出来。
- **规则**(10/28 和操作员一起定的):
  1. **要什么样子**(排法、留什么、裁什么)说不清时,先问,要一张现成的图(以前的证迹、手做的样子、截图),对着图确认之后再写代码。手上已经有例子的,先从例子里量,量完把读到的写给操作员确认。
  2. **环境里的事实**(Excel 会不会缩图、滚动条能不能读、窗口坐标)不要问人,去跑、去量。
  3. 给操作步骤之前,先确认这一轮要验证的是什么;一轮只验证一件事。
- **10/29–30 补:现场的做法看现场的文件;先确认,再写**(操作员 10/29:「the wish coding is only work on main stream needs. but the on site file knows on site workflow best. so, more confirm」):
  - 照描述写代码,只在大路货的需求上可靠(读改行、拼 PNG 一次就对)。现场的做法答案在现场的文件里:同样是 J4 的图,从里面**量的**尺寸一次就对,**没照着做的**排法错了两次。
  - 确认分三步:
    1. **挑样本**:挑一本**过了审的**本子(加瀬さん OK 过的)。现场的文件也会带着错走(K-36 的标签、K-50 复制来的红框、K-53 留下的旧图),不随手拿一本。
    2. **读回要带图**:从样本里读出排法和数字,但不只写成字(「每屏留框、第 2 屏起左切 30 px」)——**字弱,图强**。照量出的数字做一张 mock 给操作员看。
    3. **写代码先为了出 mock**:最小的代码只做出那张图让操作员确认;说对了,再往下写成 step。
  - **先问什么时候要**(截止日),再决定写多少代码:
    - **截止日快到**:手做就行。代码只做**素材集め**(截图、取文件、读日志),一块一块做,每块小,漏得少;Excel 里的排版由人做,人眼确认格式,稳。
    - **拖了很久的需求**,或者**时间充裕、以后要长期用**的,才值得写成完整的代码:那种需求要收、要做的数据多,人手慢,漏得也多;长期用的,写一次用很多次。
  - 看样本也看不出来的(AddPicture 缩图这类 Excel 自己的行为),照上面第 2 条去跑。
- **反方**(操作员说「prove me wrong」):有时候做出一版给人看,比空口问更快——人看到错的东西才说得出对的样子。这次第 1 版也确实让操作员说出了「only 1st one has it」。所以第 1 版不算白做;**错的是第 2 版**:那时候还是没要图,又猜了一次。
- **可能错在哪**:要图也要操作员花时间找、花时间贴;要求本来就清楚的时候,先问只会拖慢。这条只用于「说不清的外观要求」,只有这一次的例子。
- **来源**:10/28 横长截图的对话(DETOUR-GFIX-001.18)。
