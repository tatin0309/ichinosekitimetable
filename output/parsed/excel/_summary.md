# input/excel 全104ファイル 構造解析・抽出サマリー

- 生成日時: `2026-12-26 15:15:14`
- 解析ファイル数: **104 件**（.xlsx 100件 + .xls 4件 / エラー 0）
- 総シート数: **217 シート**
- 検出テーブル数: **836 表**
- 抽出時刻セル総数: **9689 セル**（[時] [:] [分] 3セル分割形式を含む）
- 検算アラート総数: **0 件**

## 推定レイアウト内訳（テーブル単位）

- `unknown` : **607 表**
- `bus_stop_split_colon` : **124 表**
- `matrix` : **86 表**
- `tabular_times` : **14 表**
- `station_clock` : **5 表**

## 複数シートを持つファイル（67 件）

| ファイル名 | シート数 | シート一覧 | 時刻セル | 結合セル | レイアウト |
|---|---:|---|---:|---:|---|
| 瑞山（長者滝橋以降）.XLS | 21 | 一関駅行シール, 瑞山須川行シール, 長者滝橋, 市営牧野入口, しずの上橋, しずの上橋（2）, 小河原, 入道, 入... | 182 | 0 | unknown, matrix, tabular_times |
| 循環線.xlsx | 12 | 一関市役所西, 一関警察署前 , 中野, 山目, イオン一関, 竹山, 五代町, 白幡神社前 , スーパーセンター, S... | 648 | 891 | unknown, bus_stop_split_colon |
| 板側～須川温泉.xls | 9 | 渡河点, オーレン, 一ツ石, 須川行きシール, 一関行きシール, 市野々原, 須川温泉, Sheet2, Sheet3 | 36 | 0 | unknown, matrix |
| 岩手病院～磐井中学校入口（循環線）.xls | 8 | 磐井中学校入口（2）, 磐井中学校入口, 円満寺前（2）, 円満寺前, 岩手病院前 (2), 岩手病院前, Sheet2... | 216 | 0 | unknown, matrix |
| 0  一関駅前⑨⑩のりば（時刻表・行先）.xls | 4 | ⑨番のりば(時刻表)【A4横】, ⑨番のりば(行先)【A3縦】, ⑩番のりば(時刻表)【A3縦】, ⑩番のりば(行先)【... | 0 | 0 | unknown, station_clock |
| 09水口.xlsx | 3 | 上り, 下り, Sheet1 | 26 | 36 | unknown, bus_stop_split_colon |
| 3【中尊寺】バス停時刻表(A3印刷）.xlsx | 3 | 中尊寺（時刻表　一関行き）, 中尊寺（時刻表　瀬原行き）, 地図データ | 0 | 33 | unknown, station_clock |
| 32 西小田工業団地入口.xlsx | 2 | 下り, 上り | 26 | 36 | unknown, bus_stop_split_colon |
| 4　花館.xlsx | 2 | 花館, 花館　東 | 342 | 68 | unknown, matrix |
| 31 厩橋.xlsx | 2 | 下り, 上り | 18 | 27 | unknown, bus_stop_split_colon |
| 5　才天.xlsx | 2 | 才天, 才天　東 | 54 | 34 | unknown, matrix |
| 5 新大町.xlsx | 2 | 新大町, 新大町　東 | 129 | 38 | unknown, bus_stop_split_colon |
| 4 願成寺.xlsx | 2 | 願成寺前, 願成寺前　東 | 120 | 38 | unknown, bus_stop_split_colon, matrix |
| 4　立沢入口.xlsx | 2 | 立沢入口, 立沢入口　東 | 54 | 34 | unknown, matrix |
| 3 一関一高前.xlsx | 2 | 一関一高前　1, 一関一高前　1 (2) | 174 | 45 | unknown, bus_stop_split_colon |
| 29 矢作.xlsx | 2 | 下り, 上り | 26 | 36 | unknown, bus_stop_split_colon |
| 28 須崎.xlsx | 2 | 下り, 上り | 18 | 27 | unknown, bus_stop_split_colon |
| ３　一関二高.xlsx | 2 | 一関二高, 一関二高　東 | 54 | 34 | unknown, matrix |
| 30 砂子田.xlsx | 2 | 下り, 上り | 18 | 27 | unknown, bus_stop_split_colon |
| 27 漆崎.xlsx | 2 | 下り, 上り | 18 | 27 | unknown, bus_stop_split_colon |
| 3 祥雲寺.xlsx | 2 | 祥雲寺前, 祥雲寺前　東 | 117 | 38 | unknown, bus_stop_split_colon |
| ひな形.xlsx | 2 | 願成寺前, 願成寺前　東 | 0 | 34 | unknown |
| 9  佐野.xlsx | 2 | 佐野, 佐野　東 | 342 | 68 | unknown, matrix |
| 8　上の橋通り.xlsx | 2 | 上の橋通り, 上の橋通り　東 | 54 | 34 | unknown, matrix |
| 04 機織山.xlsx | 2 | 下り, 上り | 18 | 27 | unknown, bus_stop_split_colon |
| 22 弥栄本郷.xlsx | 2 | 下り, 上り | 18 | 27 | unknown, bus_stop_split_colon |
| 01一関駅前.xlsx | 2 | 東側, 西側 | 60 | 37 | unknown, bus_stop_split_colon |
| 03　東公園前.xlsx | 2 | 東側, 東側 (2) | 45 | 32 | unknown, matrix |
| 8  祇園.xlsx | 2 | 祇園, 祇園　東 | 342 | 68 | unknown, matrix |
| 6　三反田.xlsx | 2 | 三反田, 三反田　東 | 54 | 34 | unknown, matrix |
| 6 一関駅口.xlsx | 2 | 駅口, 駅口　東 | 129 | 38 | unknown, bus_stop_split_colon |
| 5　鈴沢.xlsx | 2 | 鈴沢, 鈴沢　東 | 342 | 68 | unknown, matrix |
| 6　平泉駅前.xlsx | 2 | 平泉駅前, 0 | 152 | 75 | unknown, matrix |
| 7 毛越寺.xlsx | 2 | 毛越寺, 0 | 152 | 75 | unknown, matrix |
| 7　幸町.xlsx | 2 | 幸町, 幸町　東 | 54 | 34 | unknown, matrix |
| ７ 一関駅前⑦.xlsx | 2 | ７番線, ・ | 115 | 34 | unknown, bus_stop_split_colon |
| 25 薄衣新町.xlsx | 2 | 下り, 上り | 18 | 27 | unknown, bus_stop_split_colon |
| 10 日照.xlsx | 2 | 日照, 日照　東 | 108 | 38 | unknown, matrix |
| 10  川屋敷.xlsx | 2 | 川屋敷, 川屋敷　東 | 342 | 68 | unknown, matrix |
| 1 大町通り.xlsx | 2 | 大町通り, 大町通り　東 | 263 | 85 | unknown, bus_stop_split_colon |
| 11  大佐.xlsx | 2 | 大佐, 大佐　東 | 342 | 68 | unknown, matrix |
| 12 九鬼.xlsx | 2 | 下り, 上り | 18 | 27 | unknown, bus_stop_split_colon |
| 12  中里新町.xlsx | 2 | 中里新町, 中里新町　東 | 342 | 68 | unknown, matrix |
| 11 桜町中学校前.xlsx | 2 | 桜町中学校前, 桜町中学校前　東 | 0 | 38 | unknown |
| 1 清水.xlsx | 2 | 清水, 清水　東 | 54 | 34 | unknown, matrix |
| 07 矢ノ目沢.xlsx | 2 | 下り, 上り | 26 | 36 | unknown, bus_stop_split_colon |
| 06 沢.xlsx | 2 | 下り, 上り | 18 | 27 | unknown, bus_stop_split_colon |
| 06 小沢団地.xlsx | 2 | 東側, Sheet1 | 12 | 11 | unknown, bus_stop_split_colon |
| 08 一関流通団地前.xlsx | 2 | 下り, 上り | 26 | 36 | unknown, bus_stop_split_colon |
| 1 営業所.xlsx | 2 | 営業所, ・ | 97 | 39 | unknown, bus_stop_split_colon |
| 1　衣川橋.xlsx | 2 | 衣川橋, 衣川橋　東 | 342 | 66 | unknown, matrix |
| 09 神田.xlsx | 2 | 神田, 神田　東 | 108 | 38 | unknown, matrix |
| 2 南小学校前.xlsx | 2 | 南小学校前, 南小学校前　東 | 117 | 37 | unknown, bus_stop_split_colon, matrix |
| 2 中野.xlsx | 2 | 野中, 野中　東 | 54 | 34 | unknown, matrix |
| 2 大町角.xlsx | 2 | 大町角, 大町角　東  | 245 | 84 | unknown, bus_stop_split_colon |
| 21 弥栄小学校.xlsx | 2 | 下り, 上り | 18 | 27 | unknown, bus_stop_split_colon |
| 24 薄衣.xlsx | 2 | 下り, 上り | 18 | 27 | unknown, bus_stop_split_colon |
| 23 谷起.xlsx | 2 | 下り, 上り | 18 | 27 | unknown, bus_stop_split_colon |
| 04 七沢.xlsx | 2 | 下り, 上り | 18 | 27 | unknown, bus_stop_split_colon |
| 19 平沢.xlsx | 2 | 下り, 上り | 18 | 27 | unknown, bus_stop_split_colon |
| 14  山ノ目駅前.xlsx | 2 | 山ノ目駅前, 山ノ目駅前　東 | 342 | 68 | unknown, matrix |
| 13 苦木.xlsx | 2 | 下り, 上り | 18 | 27 | unknown, bus_stop_split_colon |
| 13  沢田入口.xlsx | 2 | 沢田入口, 沢田入口　東 | 342 | 68 | unknown, matrix |
| 15   中里市民センター前.xlsx | 2 | 中里市民センター前, 中里市民センター前　東 | 342 | 68 | unknown, matrix |
| 18  竹山.xlsx | 2 | 竹山, 竹山　東 | 342 | 68 | unknown, matrix |
| 17  配志和神社前.xlsx | 2 | 配志和神社前, 配志和神社前　東 | 342 | 68 | unknown, matrix |
| 16  山ノ目一丁目.xlsx | 2 | 山ノ目一丁目, 山ノ目一丁目　東 | 342 | 68 | unknown, matrix |

## 全ファイル一覧（104件）

| # | ファイル名 | シート | 表 | 時刻セル | 結合 | 警告 | レイアウト |
|---:|---|---:|---:|---:|---:|---:|---|
| 1 | 0  一関駅前⑨⑩のりば（時刻表・行先）.xls | 4 | 15 | 0 | 0 | 0 | unknown, station_clock |
| 2 | 0　瀬原.xlsx | 1 | 3 | 171 | 34 | 0 | unknown, matrix |
| 3 | 00 中田市営アパート前.xlsx | 1 | 3 | 27 | 20 | 0 | unknown, matrix |
| 4 | 01 市営アパート３号棟前.xlsx | 1 | 3 | 12 | 11 | 0 | unknown, bus_stop_split_colon |
| 5 | 01　促進住宅前.xlsx | 1 | 3 | 5 | 11 | 0 | unknown, bus_stop_split_colon |
| 6 | 01一関駅前.xlsx | 2 | 7 | 60 | 37 | 0 | unknown, bus_stop_split_colon |
| 7 | 02 市営アパート6号棟前.xlsx | 1 | 3 | 12 | 11 | 0 | unknown, bus_stop_split_colon |
| 8 | 02　中田南.xlsx | 1 | 3 | 5 | 11 | 0 | unknown, bus_stop_split_colon |
| 9 | 03 県営アパート前.xlsx | 1 | 3 | 12 | 11 | 0 | unknown, bus_stop_split_colon |
| 10 | 03　東公園前.xlsx | 2 | 6 | 45 | 32 | 0 | unknown, matrix |
| 11 | 04 関が丘児童公園前.xlsx | 1 | 3 | 12 | 11 | 0 | unknown, bus_stop_split_colon |
| 12 | 04 機織山.xlsx | 2 | 6 | 18 | 27 | 0 | unknown, bus_stop_split_colon |
| 13 | 04 七沢.xlsx | 2 | 6 | 18 | 27 | 0 | unknown, bus_stop_split_colon |
| 14 | 04　中通り.xlsx | 1 | 3 | 5 | 12 | 0 | unknown, bus_stop_split_colon |
| 15 | 05 小沢アパート前.xlsx | 1 | 3 | 12 | 11 | 0 | unknown, bus_stop_split_colon |
| 16 | 05　東中田.xlsx | 1 | 3 | 5 | 11 | 0 | unknown, bus_stop_split_colon |
| 17 | 06 小沢団地.xlsx | 2 | 3 | 12 | 11 | 0 | unknown, bus_stop_split_colon |
| 18 | 06 沢.xlsx | 2 | 6 | 18 | 27 | 0 | unknown, bus_stop_split_colon |
| 19 | 06　中央通り.xlsx | 1 | 3 | 5 | 12 | 0 | unknown, bus_stop_split_colon |
| 20 | 07 小沢入口.xlsx | 1 | 3 | 12 | 11 | 0 | unknown, bus_stop_split_colon |
| 21 | 07　日向前.xlsx | 1 | 3 | 5 | 12 | 0 | unknown, bus_stop_split_colon |
| 22 | 07 矢ノ目沢.xlsx | 2 | 6 | 26 | 36 | 0 | unknown, bus_stop_split_colon |
| 23 | 08 一関駅前.xlsx | 1 | 3 | 12 | 11 | 0 | unknown, bus_stop_split_colon |
| 24 | 08　一関中学校前.xlsx | 1 | 3 | 5 | 12 | 0 | unknown, bus_stop_split_colon |
| 25 | 08 一関流通団地前.xlsx | 2 | 6 | 26 | 36 | 0 | unknown, bus_stop_split_colon |
| 26 | 09　一関営業所.xlsx | 1 | 3 | 5 | 12 | 0 | unknown, bus_stop_split_colon |
| 27 | 09 神田.xlsx | 2 | 8 | 108 | 38 | 0 | unknown, matrix |
| 28 | 09水口.xlsx | 3 | 6 | 26 | 36 | 0 | unknown, bus_stop_split_colon |
| 29 | ０清明支援.xlsx | 1 | 4 | 36 | 17 | 0 | unknown, matrix |
| 30 | 1　衣川橋.xlsx | 2 | 6 | 342 | 66 | 0 | unknown, matrix |
| 31 | 1 営業所.xlsx | 2 | 7 | 97 | 39 | 0 | unknown, bus_stop_split_colon |
| 32 | 1 清水.xlsx | 2 | 8 | 54 | 34 | 0 | unknown, matrix |
| 33 | 1 大町通り.xlsx | 2 | 6 | 263 | 85 | 0 | unknown, bus_stop_split_colon |
| 34 | 10  川屋敷.xlsx | 2 | 6 | 342 | 68 | 0 | unknown, matrix |
| 35 | 10 寺田下.xlsx | 1 | 4 | 18 | 21 | 0 | unknown, bus_stop_split_colon |
| 36 | 10 日照.xlsx | 2 | 8 | 108 | 38 | 0 | unknown, matrix |
| 37 | 11  大佐.xlsx | 2 | 6 | 342 | 68 | 0 | unknown, matrix |
| 38 | 11 桜町中学校前.xlsx | 2 | 8 | 0 | 38 | 0 | unknown |
| 39 | 11 真滝駅前.xlsx | 1 | 3 | 18 | 24 | 0 | unknown, bus_stop_split_colon |
| 40 | 12  中里新町.xlsx | 2 | 6 | 342 | 68 | 0 | unknown, matrix |
| 41 | 12 九鬼.xlsx | 2 | 6 | 18 | 27 | 0 | unknown, bus_stop_split_colon |
| 42 | 13  沢田入口.xlsx | 2 | 6 | 342 | 68 | 0 | unknown, matrix |
| 43 | 13 苦木.xlsx | 2 | 6 | 18 | 27 | 0 | unknown, bus_stop_split_colon |
| 44 | 14  山ノ目駅前.xlsx | 2 | 6 | 342 | 68 | 0 | unknown, matrix |
| 45 | 14 草刈場.xlsx | 1 | 3 | 26 | 28 | 0 | unknown, bus_stop_split_colon |
| 46 | 15   中里市民センター前.xlsx | 2 | 6 | 342 | 68 | 0 | unknown, matrix |
| 47 | 15 朝日ヶ丘団地前.xlsx | 1 | 3 | 18 | 24 | 0 | unknown, bus_stop_split_colon |
| 48 | 16  山ノ目一丁目.xlsx | 2 | 6 | 342 | 68 | 0 | unknown, matrix |
| 49 | 16 石法華.xlsx | 1 | 3 | 18 | 24 | 0 | unknown, bus_stop_split_colon |
| 50 | 17  配志和神社前.xlsx | 2 | 6 | 342 | 68 | 0 | unknown, matrix |
| 51 | 18  竹山.xlsx | 2 | 6 | 342 | 68 | 0 | unknown, matrix |
| 52 | 18 一ノ沢.xlsx | 1 | 3 | 18 | 24 | 0 | unknown, bus_stop_split_colon |
| 53 | 19 平沢.xlsx | 2 | 6 | 18 | 27 | 0 | unknown, bus_stop_split_colon |
| 54 | 2 大町角.xlsx | 2 | 6 | 245 | 84 | 0 | unknown, bus_stop_split_colon |
| 55 | 2 中野.xlsx | 2 | 8 | 54 | 34 | 0 | unknown, matrix |
| 56 | 2 南小学校前.xlsx | 2 | 6 | 117 | 37 | 0 | unknown, bus_stop_split_colon, matrix |
| 57 | 20 蕎麦沢入口.xlsx | 1 | 4 | 18 | 21 | 0 | unknown, bus_stop_split_colon |
| 58 | 21 弥栄小学校.xlsx | 2 | 6 | 18 | 27 | 0 | unknown, bus_stop_split_colon |
| 59 | 22 弥栄本郷.xlsx | 2 | 6 | 18 | 27 | 0 | unknown, bus_stop_split_colon |
| 60 | 23 谷起.xlsx | 2 | 6 | 18 | 27 | 0 | unknown, bus_stop_split_colon |
| 61 | 24 薄衣.xlsx | 2 | 6 | 18 | 27 | 0 | unknown, bus_stop_split_colon |
| 62 | 25 薄衣新町.xlsx | 2 | 6 | 18 | 27 | 0 | unknown, bus_stop_split_colon |
| 63 | 26 久伝.xlsx | 1 | 4 | 18 | 21 | 0 | unknown, bus_stop_split_colon |
| 64 | 27 漆崎.xlsx | 2 | 6 | 18 | 27 | 0 | unknown, bus_stop_split_colon |
| 65 | 28 須崎.xlsx | 2 | 6 | 18 | 27 | 0 | unknown, bus_stop_split_colon |
| 66 | 29 矢作.xlsx | 2 | 6 | 26 | 36 | 0 | unknown, bus_stop_split_colon |
| 67 | 3 一関一高前.xlsx | 2 | 6 | 174 | 45 | 0 | unknown, bus_stop_split_colon |
| 68 | ３　一関二高.xlsx | 2 | 8 | 54 | 34 | 0 | unknown, matrix |
| 69 | 3 祥雲寺.xlsx | 2 | 6 | 117 | 38 | 0 | unknown, bus_stop_split_colon |
| 70 | 3【中尊寺】バス停時刻表(A3印刷）.xlsx | 3 | 14 | 0 | 33 | 0 | unknown, station_clock |
| 71 | 30 砂子田.xlsx | 2 | 6 | 18 | 27 | 0 | unknown, bus_stop_split_colon |
| 72 | 31 厩橋.xlsx | 2 | 6 | 18 | 27 | 0 | unknown, bus_stop_split_colon |
| 73 | 32 西小田工業団地入口.xlsx | 2 | 6 | 26 | 36 | 0 | unknown, bus_stop_split_colon |
| 74 | 33 雇用促進住宅入口.xlsx | 1 | 4 | 18 | 21 | 0 | unknown, bus_stop_split_colon |
| 75 | 34 梅田.xlsx | 1 | 4 | 18 | 21 | 0 | unknown, bus_stop_split_colon |
| 76 | 35 片倉前.xlsx | 1 | 4 | 18 | 21 | 0 | unknown, bus_stop_split_colon |
| 77 | 4　花館.xlsx | 2 | 6 | 342 | 68 | 0 | unknown, matrix |
| 78 | 4 願成寺.xlsx | 2 | 7 | 120 | 38 | 0 | unknown, bus_stop_split_colon, matrix |
| 79 | ４ 磐井橋.xlsx | 1 | 3 | 144 | 48 | 0 | unknown, bus_stop_split_colon |
| 80 | 4　立沢入口.xlsx | 2 | 8 | 54 | 34 | 0 | unknown, matrix |
| 81 | 5　才天.xlsx | 2 | 8 | 54 | 34 | 0 | unknown, matrix |
| 82 | 5 新大町.xlsx | 2 | 7 | 129 | 38 | 0 | unknown, bus_stop_split_colon |
| 83 | 5　鈴沢.xlsx | 2 | 6 | 342 | 68 | 0 | unknown, matrix |
| 84 | 6 一関駅口.xlsx | 2 | 7 | 129 | 38 | 0 | unknown, bus_stop_split_colon |
| 85 | 6　三反田.xlsx | 2 | 8 | 54 | 34 | 0 | unknown, matrix |
| 86 | 6　平泉駅前.xlsx | 2 | 5 | 152 | 75 | 0 | unknown, matrix |
| 87 | ７ 一関駅前⑦.xlsx | 2 | 8 | 115 | 34 | 0 | unknown, bus_stop_split_colon |
| 88 | 7　幸町.xlsx | 2 | 8 | 54 | 34 | 0 | unknown, matrix |
| 89 | 7 毛越寺.xlsx | 2 | 5 | 152 | 75 | 0 | unknown, matrix |
| 90 | 8  祇園.xlsx | 2 | 6 | 342 | 68 | 0 | unknown, matrix |
| 91 | 8　上の橋通り.xlsx | 2 | 8 | 54 | 34 | 0 | unknown, matrix |
| 92 | 9  佐野.xlsx | 2 | 6 | 342 | 68 | 0 | unknown, matrix |
| 93 | オーレン.xlsx | 1 | 3 | 8 | 10 | 0 | unknown, bus_stop_split_colon |
| 94 | コピー巻が渕.xlsx | 1 | 3 | 24 | 10 | 0 | unknown, bus_stop_split_colon |
| 95 | しずの上橋.xlsx | 1 | 4 | 72 | 27 | 0 | unknown, matrix |
| 96 | ひな形.xlsx | 2 | 4 | 0 | 34 | 0 | unknown |
| 97 | ぶなの森まつるべ館前.xlsx | 1 | 3 | 8 | 11 | 0 | unknown, bus_stop_split_colon |
| 98 | 一つ石.xlsx | 1 | 3 | 8 | 10 | 0 | unknown, bus_stop_split_colon |
| 99 | 岩手病院～磐井中学校入口（循環線）.xls | 8 | 18 | 216 | 0 | 0 | unknown, matrix |
| 100 | 循環線.xlsx | 12 | 54 | 648 | 891 | 0 | unknown, bus_stop_split_colon |
| 101 | 瑞山（長者滝橋以降）.XLS | 21 | 163 | 182 | 0 | 0 | unknown, matrix, tabular_times |
| 102 | 槻木平.xlsx | 1 | 3 | 8 | 11 | 0 | unknown, bus_stop_split_colon |
| 103 | 渡河点.xlsx | 1 | 3 | 8 | 10 | 0 | unknown, bus_stop_split_colon |
| 104 | 板側～須川温泉.xls | 9 | 65 | 36 | 0 | 0 | unknown, matrix |