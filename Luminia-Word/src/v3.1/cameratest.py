import cv2

# Initialize the default webcam (0 is usually the built-in camera)
cap = cv2.VideoCapture(0)

if not cap.isOpened():
    print("Error: Could not access the webcam.")
    exit()

print("Press SPACE to take a photo, or Q to quit.")
photo_count = 0

while True:
    # Read a single frame from the camera
    ret, frame = cap.read()
    
    if not ret:
        print("Error: Failed to grab frame.")
        break

    # Display the live camera feed in a window
    cv2.imshow("Python Camera", frame)

    # Wait 1 millisecond for a key press
    key = cv2.waitKey(1) & 0xFF

    if key == ord(' '):  # Spacebar to capture photo
        photo_count += 1
        filename = f"photo_{photo_count}.jpg"
        cv2.imwrite(filename, frame)
        print(f"Saved {filename}")

    elif key == ord('q'):  # 'q' to quit
        break

# Release the camera and close all windows
cap.release()
cv2.destroyAllWindows()
