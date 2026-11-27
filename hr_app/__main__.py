from .application import app

if __name__ == "__main__":
    from waitress import serve
    serve(app, host="0.0.0.0", port=int(__import__("os").environ.get("PORT", "5000")), threads=8)
