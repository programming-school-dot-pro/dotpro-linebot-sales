# LINE Botの土台。PythonAnywhereに置くのは、この bot フォルダの中だけ。
# いまはアクセスすると「動いています」と返すだけで、LINEの処理はまだ入っていない（13章で足す）。

from flask import Flask

# PythonAnywhereのWSGIの設定ファイルは、この app を読み込んで動かす
app = Flask(__name__)


@app.route("/")
def index():
    # ブラウザでアドレスを開いたときに返す文
    return "動いています"


# 手元のPCで「python app.py」と実行したときだけ、確かめ用のサーバーが起動する
if __name__ == "__main__":
    app.run(debug=True)
