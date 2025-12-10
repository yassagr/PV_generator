import webbrowser
import threading
from app import app 



def open_browser():
    webbrowser.open_new("http://127.0.0.1:5000/")



if __name__ == "__main__":
    # Lance le navigateur dans un thread séparé
    threading.Timer(1.5, open_browser).start()

    # Lance le serveur Flask
    app.run(debug=False, use_reloader=False)
