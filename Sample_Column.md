## 열 너비 조정

아래의 코드에서 wsDest는 타겟 시트이며, 상단에서 등록해두지 않았다면 아래와 같은 구성으로 변경합니다.  

    Worksheets("Sheet1").Range("AA:AB").ColumnWidth = 5

입력한 숫자가 엑셀의 너비에 바로 반영됩니다.  

    wsDest.Columns("AA").ColumnWidth = 5

## 열 너비 자동 조정

    wsDest.Columns("AB:AV").AutoFit

## 이벤트 정상 자동 실행 확인

    ?Application.EnableEvents   --> True 일 경우 정상 작동 중   /    False 일 경우 정상 실행 중 아님
