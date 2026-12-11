# INT6064 个人作业（独立版本）— 使用与提交清单

> **选题**：*Can Our Retention Tank Handle a Black Rainstorm? Modelling Stormwater Drainage in Hong Kong*（香港黑雨蓄水池排水建模）  
> **适用学段**：香港中三至中四（S3–S4, 14–16 岁）综合科学 / 数学 / ICT（60 分钟单节课堂）

---

## 一、文件清单与用途

| 序号 | 文件路径 | 用途说明 |
|---|---|---|
| 1 | `1_Artifact/Stormwater_Tank_STARTER_buggy.ipynb` | PRIMM 课堂起手 Notebook（含 2 个故意内置的物理/边界 bug、预置运行输出与图像、末尾学生自测断言单元） |
| 2 | `1_Artifact/Stormwater_Tank_SOLUTION.ipynb` | 完整解答与校准 Notebook（预置数据表输出与对比/校准高清图，对比 `k=0.04` 溢流 3.12m vs `k=0.06` 安全 2.77m） |
| 3 | `1_Artifact/Teacher_Notes_and_Lesson_Materials.docx` | 完整英文教案（含物理系统示意图、60 分钟流程、CT 映射表、Formative Assessment Rubric、Answer Key、APA 文献） |
| 4 | `1_Artifact/Student_Worksheet.docx` | 学生课堂工作纸（含可打印填写的 Predict & Observation Data Table、校准表与反思引导题） |
| 5 | `1_Artifact/Descriptive_Paragraph.docx` | 提交用英文描述段落（正文 **249 词**，严格在 240–275 词内）+ 结构化 GenAI 过程附录 |
| 6 | `2_Slides/Stormwater_Tank_Lesson_Plan_Slides.pptx` | 11 页 16:9 英文教学展示 PPT（已嵌入物理系统示意图、模拟对比图与 `k` 参数校准图） |
| 7 | `3_Video/Video_Script_and_Shot_List.docx` | 3 分钟教学演示英文逐字稿与分镜表（口播 **276 词**，含 `[SLIDE X]` / `[COLAB DEMO]` 切换提示） |
| 8 | `Moodle_Submission_Template.docx` | 对齐 Moodle 提交格式的 Word 汇总模板（同步更新描述段落与结构化 GenAI 附录表） |
| 9 | `README_使用与提交清单.md` | 本使用与提交说明 |

---

## 二、提交前必须由你替换的 3 项信息

1. **个人姓名与学号**  
   在以下 3 个文件中将 `[Your Name]` 和 `[Your Student ID]` 替换为你的真实姓名与学号：  
   - `1_Artifact/Descriptive_Paragraph.docx`  
   - `2_Slides/Stormwater_Tank_Lesson_Plan_Slides.pptx`（第 1 页封面）  
   - `Moodle_Submission_Template.docx`  

2. **3 分钟教学演示录屏链接与密码**  
   对照 `3_Video/Video_Script_and_Shot_List.docx` 边演示 PPT 和 Google Colab Notebook 边录制（控制在 3 分钟内），上传 Zoom 云端 / Panopto / Google Drive 后，将 URL 与密码填入 `Moodle_Submission_Template.docx` 第 3 项。

3. **网盘分享链接（开启“任何知道链接者可查看”）**  
   将整个 `1_Artifact/`、`2_Slides/`、`3_Video/` 上传至 Google Drive 或 OneDrive，并将 PPT 链接与总文件夹分享链接填入 `Moodle_Submission_Template.docx` 第 4、5 项，最后导出或直接上传该 `.docx` 至 Moodle。

---

## 三、Google Colab 与预览提示

1. 在 Google Drive / GitHub 中直接打开 `.ipynb` 即可看到预置的数据输出表与高清对比图。  
2. 打开 [Google Colab](https://colab.research.google.com/) → `File` → `Upload notebook`，运行 `STARTER_buggy.ipynb` 修复 `TODO` 后，运行末尾自测断言单元即可一键验证调试是否成功。
