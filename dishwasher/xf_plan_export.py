"""BOM part numbers beside the plan's PMS/Model.Suffix column."""
from tempfile import TemporaryDirectory
from pathlib import Path

from xf_core import plan_layout, header_name, norm


def plan_part_numbers(plan, bom):
    layout=plan_layout(plan)
    mapping={}
    if not bom or len(bom[0])<5 or norm(bom[0][4])!='PART_NO':
        raise ValueError('BOM_LIST E열 PART_NO 헤더를 확인하세요.')
    for row in bom[1:]:
        if len(row)<5:continue
        key,part=norm(row[3]),norm(row[4])
        if key and key!='.' and part:mapping.setdefault(key,set()).add(part)
    column=layout['key']+1  # zero-based, immediately right of the model key
    header=plan[layout['header']]
    reuse=column<len(header) and header_name(header[column]) in ('PN','PNO','PARTNO')
    if not reuse:
        for i, value in enumerate(header):
            if header_name(value)=='PNBOM':
                column,reuse=i,True
                break
    values=[];issues=[];matched=0
    for index,row in enumerate(plan[layout['data_start']:],layout['data_start']+1):
        key=norm(row[layout['key']]) if layout['key']<len(row) else ''
        parts=sorted(mapping.get(key,()))
        if parts:
            value='\n'.join(parts);matched+=1
        elif key and header_name(key) not in ('PMS','MODELSUFFIX','모델서픽스'):
            value=0
            issues.append({'행':index,'PMS/모델서픽스':key,'사유':'선택한 BOM에 대응 품번 없음'})
        else:value=''
        values.append((value,))
    return {'layout':layout,'column':column+1,'reuse':reuse,'values':tuple(values),
            'issues':issues,'matched':matched,'plan_width':max(map(len,plan))}


def is_column_overflow(exc):
    message=str(exc).casefold()
    return any(s in message for s in ('워크시트 밖', 'off the worksheet',
                                     'off the end of the worksheet'))


def make_room_for_part_numbers(sheet, annotation, log):
    c=annotation['column']
    def insert():
        sheet.Columns(c).Insert(Shift=-4161,CopyOrigin=0)
    try:
        insert()
        return c
    except Exception as exc:
        if not is_column_overflow(exc):raise

    count_a=sheet.Application.WorksheetFunction.CountA
    last=int(sheet.Columns.Count)
    used=sheet.UsedRange
    edge=sheet.Columns(last)
    if int(used.Column+used.Columns.Count-1)==last and count_a(edge)==0:
        # Only remove formatting from the empty physical edge of the copy.
        # CountA also detects formulas whose displayed value is empty.
        log('생산계획 사본의 맨 끝 빈 열 서식을 정리하고 P/N 열 삽입을 다시 시도합니다.')
        edge.ClearFormats()
        try:
            insert()
            return c
        except Exception as exc:
            if not is_column_overflow(exc):raise

    first=annotation['plan_width']+1
    hr=annotation['layout']['header']+1
    end=max(hr,annotation['layout']['data_start']+len(annotation['values']))
    for candidate in range(first,min(first+31,last)+1):
        if count_a(sheet.Columns(candidate))!=0:continue
        cells=sheet.Range(sheet.Cells(hr,candidate),sheet.Cells(end,candidate))
        if cells.MergeCells is False:
            log('P/N 열 삽입이 제한되어 계획표 오른쪽의 빈 열에 작성합니다.')
            return candidate
    raise ValueError('생산계획 시트에 P/N을 넣을 빈 열을 확보하지 못했습니다.')


def write_part_number_column(sheet, annotation, log=lambda _message:None):
    if sheet.ProtectContents:raise ValueError('생산계획 시트 보호를 해제해주세요.')
    layout=annotation['layout'];c=annotation['column']
    if not annotation['reuse']:c=make_room_for_part_numbers(sheet,annotation,log)
    hr=layout['header']+1;start=layout['data_start']+1
    end=start+len(annotation['values'])-1
    target=sheet.Range(sheet.Cells(hr,c),sheet.Cells(max(hr,end),c))
    target.NumberFormat='@';target.WrapText=True;target.VerticalAlignment=-4160
    sheet.Cells(hr,c).Value2='P/N' if c==layout['key']+2 else 'P/N (BOM)'
    sheet.Cells(hr,c).Font.Bold=True
    sheet.Columns(c).ColumnWidth=22
    sheet.Columns(c).Hidden=False
    if annotation['values']:
        body=sheet.Range(sheet.Cells(start,c),sheet.Cells(end,c))
        body.Value2=annotation['values']
        actual=body.Value2
        if len(annotation['values'])==1:actual=((actual,),)
        # Excel returns None rather than an empty string for blank cells.
        expected=tuple(tuple(None if v=='' else v for v in row) for row in annotation['values'])
        actual=tuple(tuple(None if v=='' else v for v in row) for row in actual)
        if actual!=expected:raise ValueError('생산계획 P/N 열 입력 검증 실패')
        body.Rows.AutoFit()
    return c


def export_plan_copy(excel, source, output, sheet_name, annotation, books, log=lambda _message:None):
    """Native Excel insertion preserves workbook format and updates references."""
    with TemporaryDirectory(dir=output.parent) as temp:
        staged=Path(temp)/output.name
        source_book=excel.Workbooks.Open(str(source),0,True)
        books.append(source_book)
        try:
            source_book.SaveCopyAs(str(staged))
        finally:
            source_book.Close(False);books.remove(source_book)
        copy=excel.Workbooks.Open(str(staged),0,False)
        books.append(copy)
        try:
            if copy.ReadOnly:raise ValueError('P/N 작성용 사본을 편집할 수 없습니다.')
            column=write_part_number_column(copy.Worksheets(sheet_name),annotation,log)
            copy.CheckCompatibility=False
            copy.Save()
        finally:
            copy.Close(False);books.remove(copy)
        staged.replace(output)
    return column
