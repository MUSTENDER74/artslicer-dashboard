import subprocess
import sys
import time
import webview

# 1. Liga o servidor Streamlit de forma invisível (liberado na rede para o Tailscale)
processo = subprocess.Popen(
    [
        sys.executable,
        "-m",
        "streamlit",
        "run",
        "app.py",
        "--server.headless",
        "true",
        "--server.address",
        "0.0.0.0",
        "--server.port",
        "8501",
    ],
     creationflags=subprocess.CREATE_NO_WINDOW,
)

# Aguarda o servidor subir
time.sleep(3)

# 2. Cria a janela nativa do aplicativo no Windows
webview.create_window(
    "ArtSlicer 3D - Painel Financeiro",
    "http://localhost:8501",
    width=1366,
    height=768,
    maximized=True,
)
webview.start()

# 3. Quando você clicar no X para fechar a janela, o servidor é encerrado na hora
processo.terminate()