import openpyxl
wb = openpyxl.load_workbook(r'D:\AppGallery\trae\项目\薪资项目\顺丰理赔项目Excel薪酬模型（修改）_新.xlsx')
ws = wb['自动测算']
for r in range(4, 16):
    a = ws[f'A{r}'].value or ''
    b = ws[f'B{r}'].value or ''
    c = ws[f'C{r}'].value or ''
    d = ws[f'D{r}'].value or ''
    e = ws[f'E{r}'].value or ''
    f = ws[f'F{r}'].value or ''
    h = ws[f'H{r}'].value or ''
    l = ws[f'L{r}'].value or ''
    m = ws[f'M{r}'].value or ''
    print(f' 行{r} {a:<6} {b:<10} C={str(c):<6} D={str(d):<8} E={str(e):<6} F={str(f)}')
    print(f'      H={str(h)}  L={str(l)}  M={str(m)}')
