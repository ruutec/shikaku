// 資格証アプリの設定。環境ごとに変えるのはこのファイルだけ。
window.APP_CONFIG = {
  // Entra のアプリ登録で発行される「アプリケーション (クライアント) ID」
  clientId: "28318359-41e3-4e1f-8a45-e26545b44b26",
  // ディレクトリ (テナント) ID
  tenantId: "a8ab9552-0568-4c7e-a442-5493f15e3f4e",
  // ホーム画面に並べるボタン。上から順に並ぶ。足すときは1行足して deploy.py
  //   外へ飛ぶだけ    … { icon: "絵文字", label: "名前", url: "https://…" }
  //   アプリの中の画面 … { icon: "絵文字", label: "名前", view: "画面の名前" }（画面は app.js と shuccho.js に作る。今は shikaku・meisai・yukyu・shuccho・calendar・genba・geppo・minna・kougu）
  //   「月報を書く」（geppo）は、個人フォルダの 月報 に出勤簿（xlsx）がある人にだけ出る
  //   給料明細のボタンは、その人の個人フォルダに明細がある時だけ出る
  //   個人フォルダのファイルを開く … { icon: "絵文字", label: "名前", personal: { folder: "フォルダ名", match: ["名前に含む語"] } }
  //     （当てはまるファイルのうち、名前がいちばん大きいもの＝新しい年度を開く。backup は除く。無い人には出ない）
  //   個人フォルダの書類を一覧で出す … { icon: "絵文字", label: "名前", docs: { folder: "フォルダ名" } }
  //     （PDF・画像を新しい名前順に並べ、押すとアプリの中で開く。中身は端末に保存しない。無い人には出ない）
  //   みんなで使うファイルを開く … { icon: "絵文字", label: "名前", shared: { folder: "SharePoint のフォルダのアドレス", match: ["名前に含む語"] } }
  //     （選び方は上と同じ。スマホでは Excel アプリで、入力できる形で開く。
  //       mode: "view" を足すと「見るだけ」で開くよう頼むが、Android の Excel では効かず入力できた＝あてにしない）
  //   みんなで使う書類をアプリの中で開く … { icon: "絵文字", label: "名前", sharedDoc: { folder: "SharePoint のフォルダのアドレス", match: ["名前に含む語"] } }
  //     （PDF・画像のうち、名前がいちばん大きいもの＝新しい年度を開く。端末には保存しない）
  //   sub: "小さい説明" を足すと、名前の下に出る
  //   trial: true を足すと、試作の画面になる。右上メニューの「試作の画面を出す」を押した端末（押せるのは全員の個人フォルダが見える人）と、
  //     アドレスに ?trial を付けて開いた端末、PC の確認用（?local）にだけ出る。社員のスマホには出ない
  //     （trial: true のボタンが1つも無い間は、メニューの「試作の画面を出す」も出ない）
  //   lock: true を足すと、中身を開く前にスマホの指紋・顔・暗証番号で確かめる（給料明細と、書類を一覧で出すボタンで効く）
  tiles: [
    { icon: "🪪", label: "資格証", view: "shikaku" },
    { icon: "💴", label: "給料明細", view: "meisai", lock: true },
    { icon: "✏️", label: "月報を書く", sub: "スマホで入力", view: "geppo" },
    { icon: "📝", label: "月報", sub: "Excelで開く", personal: { folder: "月報", match: ["出勤簿", "勤退表"] } },
    { icon: "🌴", label: "有給", view: "yukyu" },
    { icon: "🗓️", label: "会社カレンダー", sharedDoc: { folder: "https://inteclink.sharepoint.com/sites/msteams_620f23/Shared Documents/00_会社共通マスター/01_社内規定・マニュアル", match: ["会社カレンダー"] } },
    { icon: "📆", label: "自分の予定", view: "calendar" },
    { icon: "👥", label: "みんなの予定", sub: "シフト・休みの希望", view: "minna" },
    { icon: "📁", label: "現場フォルダ", view: "genba" },
    { icon: "🧳", label: "出張精算", view: "shuccho" },
    { icon: "📅", label: "シフト", sub: "Excelで開く", shared: { folder: "https://inteclink.sharepoint.com/sites/msteams_620f23/Shared Documents/04_社員ポータル/01_シフト表", match: ["シフト表"] } },
    { icon: "🩺", label: "健康診断", docs: { folder: "健康診断" }, lock: true },
    { icon: "📘", label: "ハンドブック", url: "https://intec.link/handbook/" },
    // 工具・計測器の「だれが持っているか」（2026-12-09 試験運用）
    { icon: "🧰", label: "工具", sub: "試験運用中", view: "kougu" },
  ],
  // 工具：一覧（kougu_list.py が台帳2冊から作る。アプリは読むだけ）と、持ち主（アプリが書く）
  kouguList: "https://inteclink.sharepoint.com/sites/msteams_620f23/Shared Documents/04_社員ポータル/05_アプリ用データ/工具一覧.json",
  kouguState: "https://inteclink.sharepoint.com/sites/msteams_620f23/Shared Documents/04_社員ポータル/05_アプリ用データ/工具の持ち主.json",
  // 個人フォルダ（この下に 番号_氏名 が並ぶ）。給料明細は、その中の meisaiFolder を読む
  personalUrl: "https://inteclink.sharepoint.com/sites/msteams_620f23/Shared Documents/04_社員ポータル/03_個人フォルダ",
  meisaiFolder: "給料明細",
  // 有給は、個人フォルダのこのフォルダにある json（月報集計ソフトが毎回書き出す）を読む。ある人にだけボタンが出る
  yukyuFolder: "有給管理表",
  // 出張精算の選択肢（案件・行き先・区間の距離・手当の金額）。出した報告は、個人フォルダの「出張精算」に PDF で入る
  shucchoMaster: "https://inteclink.sharepoint.com/sites/msteams_620f23/Shared Documents/04_社員ポータル/02_出張精算/行き先リスト.json",
  // 現場フォルダ：シフト表の略称 → 案件フォルダ の対応表と、ドキュメントの一番上のアドレス
  genbaMap: "https://inteclink.sharepoint.com/sites/msteams_620f23/Shared Documents/04_社員ポータル/05_アプリ用データ/現場フォルダ対応.json",
  genbaRoot: "https://inteclink.sharepoint.com/sites/msteams_620f23/Shared Documents",
  // 休みの希望：OK を出す人の氏名（approver）と、知らせのメールの宛先（mail）を書いた json。宛先を外に出さないよう SharePoint に置く
  kibouConf: "https://inteclink.sharepoint.com/sites/msteams_620f23/Shared Documents/04_社員ポータル/05_アプリ用データ/休み希望.json",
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
