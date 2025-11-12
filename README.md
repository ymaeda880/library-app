# library_app

- プロジェクトルート: `/Users/macmini2025/projects/library_project`
- アプリディレクトリ: `/Users/macmini2025/projects/library_project/library_app`

# 起動方法

cd ~/projects/library_project/api_app
bash start_api.sh

2. /health で確認

再起動してから http://localhost:8787/health を開くと、
csv_path が …/web_front/SKS_booklist_sample.csv を指している
rows が 0 ではない
TITLE_IDX >= 0 になっている
ことを確認してください

3. index_cards.html を右クリックして，open with live server を選択．
