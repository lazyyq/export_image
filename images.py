import os
import sys
import time

import xlwings as xw

TMP_XLSX = "_tmp_excel.xlsx"  # 현재 폴더에 생성

# Excel 상수
XL_SCREEN = 1   # xlScreen
XL_BITMAP = 2   # xlBitmap


def export_images(image_paths, output_dir="output"):
    os.makedirs(output_dir, exist_ok=True)
    results = []

    tmp_xlsx = os.path.abspath(TMP_XLSX)

    # 시작 전 기존 임시 파일 제거
    if os.path.exists(tmp_xlsx):
        os.remove(tmp_xlsx)

    app = xw.App(visible=False, add_book=False)
    app.display_alerts = False
    try:
        for img in image_paths:
            if not os.path.isfile(img):
                print(f"[건너뜀] 파일 없음: {img}")
                continue

            # 1) 이미지 하나당 새 워크북에 삽입 후 저장
            wb = app.books.add()
            try:
                sht = wb.sheets[0]
                sht.pictures.add(os.path.abspath(img), left=0, top=0)
                if os.path.exists(tmp_xlsx):
                    os.remove(tmp_xlsx)
                wb.save(tmp_xlsx)
            finally:
                wb.close()

            # 2) 저장한 xlsx를 Excel로 다시 열어 그림을 내보냄
            wb = app.books.open(tmp_xlsx)
            try:
                extracted = _export_pictures(wb, img, output_dir)
            finally:
                wb.close()

            results.extend(extracted)
            for e in extracted:
                print(f"[완료] {img} -> {e}")
    finally:
        app.quit()
        if os.path.exists(tmp_xlsx):
            os.remove(tmp_xlsx)

    return results


def _export_pictures(wb, original_name, output_dir):
    """워크북의 모든 시트에 있는 그림을 원본 이름 기반 PNG로 저장."""
    base = os.path.splitext(os.path.basename(original_name))[0]
    pics = [(sht, pic) for sht in wb.sheets for pic in sht.pictures]
    saved = []

    for i, (sht, pic) in enumerate(pics):
        suffix = "" if len(pics) == 1 else f"_{i + 1}"
        out_path = os.path.abspath(os.path.join(output_dir, f"{base}{suffix}.png"))
        _export_picture(sht, pic, out_path)
        saved.append(out_path)

    return saved


def _export_picture(sht, pic, out_path, retries=5):
    """그림 -> 클립보드 -> 같은 크기의 빈 차트에 붙여넣기 -> Chart.Export."""
    sht.activate()
    shape = sht.api.Shapes(pic.name)

    co = sht.api.ChartObjects().Add(0, 0, shape.Width, shape.Height)
    try:
        chart = co.Chart
        # 차트 테두리/배경 제거 (테두리선이 이미지에 섞이지 않게)
        chart.ChartArea.Format.Line.Visible = 0
        chart.ChartArea.Format.Fill.Visible = 0

        # 클립보드 작업은 가끔 실패하므로 재시도
        for attempt in range(retries):
            try:
                shape.CopyPicture(XL_SCREEN, XL_BITMAP)
                co.Activate()
                chart.Paste()
                break
            except Exception:
                if attempt == retries - 1:
                    raise
                time.sleep(0.2)

        if os.path.exists(out_path):
            os.remove(out_path)
        chart.Export(out_path, "PNG")
    finally:
        co.Delete()


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("사용법: python export_images.py <이미지1> [이미지2 ...]")
        sys.exit(1)

    export_images(sys.argv[1:])
