# PSD Viewer

CO2 PSD形式・BELMaster形式（xlsx）およびタブ区切りテキスト（tsv/txt/csv）のPSD解析出力を
アップロードして、任意のX軸・Y軸でグラフ表示するStreamlitアプリです。

- 複数ファイルの重ね書き
- 吸着質（CO2/N2/その他）ごとのグラフ分け（自動判定、手動修正可）
- 横軸の表示範囲スライダー
- グラフ画像（PNG/SVG/PDF）・CSVのダウンロード

## ローカルで実行

```bash
pip install -r requirements.txt
streamlit run psd_viewer.py
```

## Streamlit Community Cloudでの公開

このリポジトリをそのまま [share.streamlit.io](https://share.streamlit.io) に接続し、
メインファイルを `psd_viewer.py` に指定してデプロイしてください。
