# GPU-Stress (1.0.3)

A small, **100% portable** tool for Windows that puts your graphics card under load, so you can test how
your PC behaves when the GPU works hard: temperatures, fan noise, power, stability.  
GPU-Stress has a **3D load** and a **2D load** that you can turn up step by step, and a short self-running
**demo** that ends with a score.

---

## Screenshots

### The settings window

![GPU-Stress - the settings window with the 3D load](./screenshot1.png)

### 3D load (Heavy)

![GPU-Stress - the 3D load running at the Heavy preset](./screenshot2.png)

### 2D load (20,000 sprites)

![GPU-Stress - the 2D load running with OpenGL](./screenshot3.png)

### The demo: choose a resolution and a level

![GPU-Stress - the demo settings with the four levels](./screenshot8.png)

### The demo: valley flight, hall of lights, particle storm, score

![GPU-Stress demo - valley flight](./screenshot4.png)

![GPU-Stress demo - hall of lights](./screenshot5.png)

![GPU-Stress demo - particle storm](./screenshot6.png)

![GPU-Stress demo - the score](./screenshot7.png)

(The screenshots were taken in a virtual machine, so the frame rates in them are low.)

---

## Features

- **3D load:** lit 3D shapes, see-through full-screen layers and a shader loop for every pixel. Set each
  one on its own: triangles per frame (geometry), fill layers (fill rate) and shader loops per pixel
  (shader power).
- **2D load:** up to 200,000 moving, turning, see-through sprites. The graphics card computes their motion
  itself. Tick **Draw with GDI (CPU)** to draw the same picture with the processor instead, and compare.
- **Presets:** Light, Medium, Heavy and Max, or your own values (Custom).
- **Demo with a score:** about 75 seconds with three scenes made by the program itself: a flight down a
  valley, a hall of moving colored lights with a mirror floor, and a storm of particles. At the end you
  get a score and the frame rate of each scene. Choose 800x600, 1280x720 or 1920x1080; scores compare at
  the same level and resolution.
- **Four demo levels:** **Light** shows how many frames per second your card can put out at all;
  **Medium** and **Heavy** add work step by step; **Extreme** is meant to be too much for any card (more
  shader work per pixel, dozens of extra lit objects, millions of particles).
- **Live figures:** frames per second (now, average, lowest, highest), frame time, elapsed time and a frame
  time graph. After each run the result is shown in the main window.
- **Safe ramp-up:** a load starts small and grows step by step. If a single frame ever takes longer than
  half a second, GPU-Stress lowers the load, so Windows does not reset the graphics card.
- **Windowed or full screen:** choose the window size, or full screen (F11 switches during a run).
- **Duration:** a set number of seconds, or until you stop it (Esc).
- **Works on almost any graphics card:** GPU-Stress uses OpenGL. Without modern shaders it still runs,
  with simpler drawing.
- **Portable:** No installation required. Preferences are saved in the Windows registry for your
  convenience, but no other changes are made to your PC.

---

## Usage

1. **Choose a test:** 3D, 2D or Demo.
2. **Choose a load:** click a preset (Light, Medium, Heavy, Max), or type your own values.
   - **3D:** triangles per frame, fill layers, shader loops per pixel.
   - **2D:** sprites per frame, sprite size, and Draw with GDI (CPU) to compare.
   - **Demo:** the resolution and the level (Light, Medium, Heavy, Extreme).
3. **Choose the window size and the duration** (0 = until stopped), and Full screen if you like.
4. **Click Start.** The test opens in its own window and shows its figures in the top left corner.
5. **Press Esc** to stop early. The result appears in the status bar of the main window.

Keys during a run: **Esc** stops, **F11** switches between window and full screen.

---

## Notes

- **A long, heavy run makes the graphics card hot and loud.** That is the point, but keep an eye on the
  temperature (Task Manager shows it on the Performance tab for most cards) and stop if anything looks
  wrong. Make sure the PC is well cooled.
- The Max preset is meant to be too heavy for most cards. GPU-Stress then lowers the load by itself and
  shows by how much ("Work 25%").
- On the test PC (GeForce GTX 1060 3GB), the Heavy preset of the 3D load kept the card at
  95-98% load for 10 minutes at a steady 78-79 C. At 1280x720 the demo scored about 254,000 (Light),
  164,000 (Medium), 34,000 (Heavy) and 6,700 (Extreme); Extreme kept the card at 86-100% load and drew up
  to 118 W. Two runs of the same level scored within about 1% of each other.
- Tested on Windows 10 and Windows 11.

---

## Recent changes

(1.0.3):
- Keeps Windows' common controls library loaded until GPU-Stress has closed, so that closing cannot crash it.

(1.0.2):
- Fixed: the 3D and 2D loads ran at full strength only once per program start. Every later run stayed at
  1.6% of the set load until the program was restarted.

(1.0.1):
- Fixed: on Windows XP the program stopped at once with "Run-time error 50003". Its icons now also have
  256-color images, which XP can load.

(1.0.0):
- First release.
- The taskbar icon now also changes while the demo runs (it could keep the idle icon while the demo was
  being prepared).

(0.6.0, working preview):
- The demo has four levels, from Light (how fast can the card go) to Extreme (fry the GPU), each with its
  own score. Medium is the demo of 0.5.0.
- An icon: a graphics card, which catches fire while a test runs (also on the taskbar).

(0.5.0, working preview):
- First public version: 3D load, 2D load (OpenGL and GDI), the demo with a score, presets, full screen,
  live figures and the frame time graph.

---

## License

[MIT License](LICENSE)  
Copyright © Ubehage

---

## Credits

Created by Ubehage  
[GitHub Profile](https://github.com/Ubehage)
