import tkinter as tk
from app.ui.entegre_panel_tff_otomatik_v4 import TemsilciPanelApp, SplashScreen


def close_pyinstaller_splash():
    try:
        import pyi_splash
        pyi_splash.update_text("Yükleme tamamlandı...")
        pyi_splash.close()
    except Exception:
        pass

def main():
    root = tk.Tk()
    root.withdraw()

    close_pyinstaller_splash()

    splash = SplashScreen(root)
    splash.set_status("Sistem başlatılıyor...")
    splash.set_progress(10)

    app_holder = {"app": None}

    def update_splash(status, progress):
        splash.set_status(status)
        splash.set_progress(progress)

    def step_1():
        update_splash("Kaynak dosyalar kontrol ediliyor...", 25)
        root.after(500, step_2)

    def step_2():
        update_splash("Ana arayüz hazırlanıyor...", 45)
        root.after(500, step_3)

    def step_3():
        update_splash("Panel bileşenleri yükleniyor...", 70)
        app_holder["app"] = TemsilciPanelApp(root)

        close_pyinstaller_splash()

        root.after(500, step_4)

    def step_4():
        update_splash("Son kontroller yapılıyor...", 90)
        root.after(400, step_5)

    def step_5():
        update_splash("Hazır", 100)
        root.after(400, show_main_app)

    def show_main_app():
        splash.close()
        root.deiconify()

    root.after(300, step_1)
    root.mainloop()


if __name__ == "__main__":
    main()