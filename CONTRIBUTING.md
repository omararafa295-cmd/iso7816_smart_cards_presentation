# Contributing Guide (دليل تعديل الجزء الخاص بيك)

## بالعربي (سريع جداً)
1. اعمل **Fork** للريبو على حسابك في GitHub، وبعدها اعمل `git clone`.
2. اعمل Branch جديدة باسم جزئك:
   ```bash
   git checkout -b part-0N-notes
   ```
3. افتح **ملفك بس** جوه فولدر `parts/`:
   - عدّل كلام النوتس جوه قاموس `NOTES = { ... }` بالعامية المصرية (ممنوع تحط هيدر زي `[الوقت]`، سيب الكلام اللي هتقوله بس).
   - أو عدّل محتوى السلايدات جوه نفس الملف لو احتجت.
4. اختبر إن ملفك شغال ومن غير أي أخطاء:
   ```powershell
   pip install -r requirements.txt
   python build.py --part N --validate
   .\scripts\render_qa.ps1 -InputPptx dist\part_0N_preview.pptx -OutDir dist\qa_part_0N
   ```
5. ارفع التعديل على الـ Fork بتاعك واعمل **Pull Request** للريبو الأساسي.

---

## English Workflow
1. Fork this repository and clone your fork.
2. Create a branch: `git checkout -b part-0N-update`.
3. Edit **only** your assigned `parts/part_0N_*.py` file (slides + `NOTES`).
4. Run `python build.py --part N --validate` and inspect `dist/qa_part_0N/grid.png`.
5. Push and open a Pull Request. GitHub Actions will automatically validate the full 32-slide build and layout auditor!
