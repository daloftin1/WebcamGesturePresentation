import cv2, mediapipe as mp
from webcam import open_camera
cap, name=open_camera(cv2,0,'dshow')
options=mp.tasks.vision.HandLandmarkerOptions(base_options=mp.tasks.BaseOptions(model_asset_path='hand_landmarker.task'),running_mode=mp.tasks.vision.RunningMode.VIDEO)
try:
    with mp.tasks.vision.HandLandmarker.create_from_options(options) as detector:
        count=0
        for i in range(30):
            ok,frame=cap.read()
            if not ok: raise RuntimeError('Read failed')
            result=detector.detect_for_video(mp.Image(image_format=mp.ImageFormat.SRGB,data=cv2.cvtColor(frame,cv2.COLOR_BGR2RGB)),i*33)
            count+=bool(result.hand_landmarks)
        print(f'PASS: 30 live frames processed; hand present in {count} frames')
finally:
    cap.release()
import win32com.client
try:
    app=win32com.client.GetActiveObject('PowerPoint.Application')
    print('Running PowerPoint slideshow windows:',app.SlideShowWindows.Count)
except Exception as exc:
    print('PowerPoint not available for live verification:',exc)
