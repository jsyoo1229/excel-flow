# Excel Flow · CSV 취합과 정리

저장소 폴더에서 아래 명령을 실행한 후 오른쪽 위에서 한국어를 선택하세요.

    python -m pip install -r requirements.txt
    python gui.py

입력 폴더로 `samples/ko`를 선택하고 저장할 파일을 지정하세요. 빈칸이 있는 행을 삭제하면 주문 4행에서 중복 1행과 누락 1행을 제외하고 2행을 저장합니다. 원본 열 이름은 유지합니다. UTF-8을 먼저 읽고 디코딩에 실패하면 CP949를 시도합니다.

터미널에서도 실행할 수 있습니다.

    python main.py samples/ko orders.xlsx --lang ko

빈칸이 있는 행을 남길 때는 `--keep-missing`을 붙이세요. 영어는 `--lang en`입니다. 기존 배포용 실행 파일에는 소스 변경이 자동 반영되지 않습니다.
