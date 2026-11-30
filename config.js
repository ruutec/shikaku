// 資格証アプリの設定。環境ごとに変えるのはこのファイルだけ。
window.APP_CONFIG = {
  // Entra のアプリ登録で発行される「アプリケーション (クライアント) ID」
  clientId: "28318359-41e3-4e1f-8a45-e26545b44b26",
  // ディレクトリ (テナント) ID
  tenantId: "a8ab9552-0568-4c7e-a442-5493f15e3f4e",
  // ホーム画面に並べるボタン。上から順に並ぶ。足すときは1行足して deploy.py
  //   外へ飛ぶだけ    … { icon: "絵文字", label: "名前", url: "https://…" }
  //   アプリの中の画面 … { icon: "絵文字", label: "名前", view: "画面の名前" }（画面は app.js に作る。今は shikaku だけ）
  //   sub: "小さい説明" を足すと、名前の下に出る
  tiles: [
    { icon: "🪪", label: "資格証", view: "shikaku" },
    { icon: "📘", label: "ハンドブック", url: "https://intec.link/handbook/" },
  ],
  // 資格証フォルダ（この下に 氏名フォルダ が並ぶ）
  folderUrl: "https://inteclink.sharepoint.com/sites/msteams_620f23/Shared Documents/00_会社共通マスター/03_資格/01_インテック",
  // 氏名フォルダの中で表示する場所。only があるフォルダは、名前にその語を含むファイルだけ出す
  sections: [
    { folder: "01_国家資格", label: "国家資格" },
    { folder: "02_技能講習・特別教育", label: "技能講習・特別教育" },
    { folder: "03_その他", label: "カード", only: ["キャリアアップカード", "住宅電気工事センター", "東京電力カード"] },
  ],
  // M365 の表示名（空白を除く）と氏名フォルダ名が違う人だけ、メールアドレス → フォルダ名 を書く
  nameMap: {},
};
