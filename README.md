# Face Recognition Based Attendance Monitoring System

An automated attendance management system that uses computer vision to identify students/employees and log their attendance in real-time into Excel sheets.

## 🚀 Features

Real-time Face Detection: Uses OpenCV and Haar Cascades for fast and accurate face detection.
LBPH Recognition: Utilizes the Local Binary Patterns Histograms algorithm for high-accuracy face identification.
Excel Integration: Automatically generates and manages `.xlsx` files with autofitting columns using `openpyxl`.
Smart Security: Password-protected administrative operations with Caps Lock detection.
Data Management: Built-in tools to manage registration data and clean up training images.

## 🛠️ Technologies Used

Python 3.10+
OpenCV: For image processing and face recognition.
Tkinter: For the Graphical User Interface (GUI).
Pandas & Openpyxl: For data manipulation and Excel reporting.
Pillow (PIL): For image handling within the UI.

## 📂 Project Structure

- `main.py`: The primary application script containing the GUI and core logic.
- `haarcascade_frontalface_default.xml`: Pre-trained model for detecting human faces.
- `TrainingImage/`: Directory where captured face samples are stored.
- `Attendance/`: Directory where daily attendance Excel sheets are saved.
- `StudentDetails/`: Contains the master registration record (`StudentDetails.csv`).

## 🔧 Installation & Setup

### 1. Clone the repository
```bash
git clone [https://github.com/Palala-Lekha/Face_Recognition_System.git](https://github.com/Palala-Lekha/Face_Recognition_System.git)
cd Face_Recognition_System

```

### 2. Install Dependencies

Ensure you have Python installed, then run the following command in your terminal:

```bash
pip install opencv-contrib-python pandas openpyxl pillow tk-tools pytest-shutil

```

### 3. Run the Application

```bash
python main.py

```

## 📝 How to Use

1. Registration: Enter the ID and Name of the person, then click "Take Images". The camera will  capture 100 samples.
2. Training: Click "Train Images". This generates the `Trainner.yml` file used for recognition.
3. Attendance: Click "Automatic Attendance". The system will open the camera, recognize the face, and log the time/date in the Excel file.
4. Reports: Check the `Attendance/` folder for the generated `.xlsx` reports.

## 📧 Contact

For any queries or support, feel free to reach out:

* Email: reddyplekha@gmail.com

```