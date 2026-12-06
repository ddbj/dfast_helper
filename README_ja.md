# dfast_helper

[English](README.md) | 日本語

[DFAST](https://dfast.ddbj.nig.ac.jp/) REST API 用のバッチ投入ツールです。
ゲノムの一覧と DDBJ 登録用メタデータを、Excel ブック (全ジョブ共通の DFAST Core
パラメータも記入) または TSV ファイル ([Excel を使わない場合](#excel-を使わない場合-ゲノムの-tsv-ファイル)
を参照) に書きます。スクリプトはゲノムをアップロードし、ゲノムごとに DFAST Core
ジョブを 1 つずつ実行し、各ジョブの状態を (ブックと TSV ファイルに) 記録して、結果を
ダウンロードします。DDBJ 登録用ファイルを ddbj-validator で検証することもできます。

## 必要なもの

- Python 3.10 以上。次のいずれかの方法で実行します。
  - [uv](https://docs.astral.sh/uv/): `uv run dfast_batch.py ...` で、スクリプト内に
    書かれた依存パッケージが自動でインストールされます。
  - [pipx](https://pipx.pypa.io/) 1.4 以上: `pipx run dfast_batch.py ...` でも同じです。
  - pip: 依存パッケージを一度インストールしてから、`python` で実行します。

    ```sh
    python3 -m venv .venv
    source .venv/bin/activate          # Windows: .venv\Scripts\activate
    pip install -r requirements.txt
    python dfast_batch.py ...
    ```

  以下の例では `uv run` を使っています。pipx や pip の場合は `pipx run` または
  `python` に読み替えてください。
- DDBJ アカウントと DFAST の **スクリプト用トークン**
  (DFAST ウェブサイト → 各ワークフローのページ → "Batch Runs and API" → "Create Token")。
  有効期間は 7 日間です。次のいずれかの方法で渡します (上から順に、最初に見つかったものを使います)。
  1. `--dfast-token` オプション
  2. 環境変数 `DFAST_TOKEN`
  3. ブックの `settings` シートの `DFAST_TOKEN` 行

  ファイルに保存しておく場合は、`.env.example` を `.env` にコピーして `DFAST_TOKEN=` に
  記入し、`uv run --env-file .env dfast_batch.py ...` で実行します
  (`.env` は git の管理対象外です)。pipx と python は `.env` を読みません。環境変数を
  設定する (`export DFAST_TOKEN=...`、Windows では `set DFAST_TOKEN=...`) か、
  settings シートを使ってください。

  ブックに書いたトークンはファイルと一緒に渡ってしまいます。ブックを共有する前に消してください。

  トークンは、発行したウェブサイトの DFAST サーバーでしか使えません。スクリプトは
  トークンから接続先を選びます。beta サイト (`dfast-beta.ddbj.nig.ac.jp`) のトークンなら
  beta サーバー、それ以外なら `dfast.ddbj.nig.ac.jp` に接続します。新しい DFAST が公開
  されるまで `dfast.ddbj.nig.ac.jp` では legacy 版が動いているため、その旨のエラーを表示して
  止まります。接続先を自分で指定するには `--server production`、`--server beta` または URL を
  渡します (環境変数 `DFAST_SERVER` でも可)。`init` は、`dfast.ddbj.nig.ac.jp` で新しい DFAST が
  使えるようになればそちらを、それまでは beta サーバーを使います。

## 使い方

```sh
# 1. FASTA ファイルのディレクトリ (と、任意でメタデータファイル) からブックを作る
uv run dfast_batch.py init batch.xlsx --genomes genomes/ --metadata metadata/
#    (params シートにはサーバーのデフォルト値が入ります。別の値から始めるには --request request.json)

# 2. batch.xlsx を Excel で編集して閉じる

# 3. 投入し、全ジョブの終了を待って、各ジョブの結果をダウンロードする
export DFAST_TOKEN=...   # または --dfast-token ...、または settings シート
uv run dfast_batch.py run batch.xlsx --batch-name isolates-2026-12 --format ddbj,gbk
```

[`examples/batch_example.xlsx`](examples/batch_example.xlsx) には、ゲノムの種類ごとに
記入例を 1 シートずつ用意しています。`minimum` (`file`、`organism`、`strain`、
`locus_tag_prefix` のみ)、`wgs` (ドラフトゲノム)、`gnm` (完全長ゲノム)、
`mag-wgs` (ドラフト MAG)、`mag` (完全長 MAG) で、各シートにはその種類で使う列だけが
あります。これらは未発表ゲノムの典型的な登録例で、`status` (空なら DFAST が
`Unpublished` を補い、その場合 `year` は不要)、コンソーシアム、雑誌、ページの列はありません。
`all` シートには全ての列と各種類の行があります。ドラフトと完全長ゲノムが
混ざるなど、種類が混在するバッチはここから始めてください。シートは `--sheet` で
選びます (例: `run batch_example.xlsx --sheet gnm`)。登録者やアクセッション番号は
ダミーで、FASTA ファイル (`genomes/*.fna`) は含まれていません。コピーして、`file` 列に
自分のファイルを指定してください。このブックは
[`examples/make_example.py`](examples/make_example.py) で作成しています。

ステップごとに実行することもできます。

```sh
uv run dfast_batch.py submit   batch.xlsx --batch-name isolates-2026-12
uv run dfast_batch.py status   batch.xlsx
uv run dfast_batch.py download batch.xlsx --format zip --outdir results
```

| コマンド | 内容 |
| --- | --- |
| `init` | ブックを作る |
| `submit` | そのバッチでまだジョブのないゲノムを検証して投入する |
| `one` | ブックを使わずに FASTA ファイル 1 つを検証して投入する (`--metadata`、`--organism`、`--strain`、`--locus-tag-prefix`、`--request`、`--param KEY=VALUE`)。`runs.tsv` に記録される |
| `status` | ジョブの状態を更新して表示する |
| `download` | `COMPLETE` のジョブの結果をダウンロードする |
| `run` | `submit` の後、全ジョブが終わるまで `--interval` 秒 (60) ごとに確認し、`download` する (`--validate` を付けると `validate` も) |
| `cancel` | `QUEUED` / `RUNNING` のジョブをキャンセルする (確認あり。`--yes` で省略) |
| `delete` | サーバー上のジョブを削除する (確認あり。`--yes`)。実行中のジョブは先にキャンセルする |
| `validate` | `COMPLETE` のジョブの DDBJ 登録用ファイル (`.ann`、`.fasta`) を ddbj-validator で検証する (後述) |

`status`、`download`、`cancel`、`delete` には、ブック、ジョブ記録の TSV ファイル、
またはジョブ ID (`--run-id ID ...`) を渡します。`--batch-name` で 1 つのバッチの
ジョブだけを選べます。

### Excel を使わない場合: ゲノムの TSV ファイル

`submit` と `run` には、ブックの代わりに TSV ファイル (`.tsv`) も渡せます。`genomes`
シートと同じ列を持つファイルで (見出し行のあと 1 行 1 ゲノム。`file` は TSV ファイルからの
相対パス)、`init` に `.tsv` の名前を渡すと作成できます。
[`examples/genomes_example.tsv`](examples/genomes_example.tsv) は、example ブックの `all`
シートと同じ列と行 (各種類のゲノム 1 行ずつ) の記入例です。

```sh
uv run dfast_batch.py init genomes.tsv --genomes genomes/ --metadata metadata/
uv run dfast_batch.py run genomes.tsv --param modules=amr,vf --email you@example.org --format ddbj
uv run dfast_batch.py status genomes.tsv      # genomes.runs.tsv を読む
```

`params` シートと `settings` シートはありません。パラメータはサーバーのデフォルト値
(または `--request request.json` の `wfParams`) で、`--param KEY=VALUE` (複数指定可) で
変更します。メールアドレスは `--email`、トークンは `--dfast-token` か `DFAST_TOKEN` で
渡します。ジョブは `<名前>.runs.tsv` に記録され、バッチ名はファイル名から `.tsv` を除いた
ものになります。`--param` はブックでも使え、`params` シートの値を上書きします。

### ジョブの記録

投入した各ジョブは 2 か所に、同じ列 (`file`、`title`、`batch_name`、`run_id`、
`state`、`submitted_at`、`updated_at`、後述のサマリー列、`output`、`record_id`、
`validator`、`message`) で記録されます。

- ブックの `runs` シート
- ブックと同じ場所の TSV ファイル `<ブック名>.runs.tsv` (`--runs-tsv` で変更可)

TSV ファイルを先に書き込むので、ブックを保存できなかった場合もジョブ ID は残ります。
TSV ファイルはブックの代わりに使えます (例: Excel のないサーバー上で
`uv run dfast_batch.py status batch.runs.tsv`)。TSV ファイルを渡したコマンドは
TSV ファイルだけを更新します。ブックは次にブックを渡したときに追いつきます
(TSV ファイルにだけあるジョブは `runs` シートに追加され、両方にあるジョブは最後に
更新された方の行が残ります)。

`submit` は、同じバッチで既にジョブのあるゲノム (`file`) を飛ばします。ただし、
そのジョブが `FAILED`、`CANCELED`、`DELETED` の場合は再投入します。事前チェックで
不合格 (`INVALID`) または投入に失敗 (`NOT_SUBMITTED`) したゲノムには、`message` に
理由を書いた行が作られ、次の `submit` で再試行されます。全てのゲノムをもう一度
実行するには、新しい `--batch-name` を指定してください。

`submit` はアップロードの前に、25 MB を超える (gzip の場合は展開後も) FASTA ファイルや
`>` で始まるヘッダー行のない FASTA ファイルを止め、シートの 2 行以上に同じ `file` や
`locus_tag_prefix` があれば警告します。

アップロードした FASTA ファイルを読めるのは 12 時間です。DFAST の計算機が混んで
いて、ジョブが開始までそれ以上待つと失敗します。その場合は `submit` (または `run`) を
もう一度実行すると、`FAILED` のゲノムが再投入されます。

`--email ADDRESS` (または `settings` シートの `notification_email`) を指定すると、
ジョブが終わったときに DFAST からそのアドレスにメールが届きます。近い時間に
終わったジョブは 1 通にまとめられます。

#### ジョブのサマリー

ジョブが `COMPLETE` になると、`status` (および最初に状態を確認する `run`、
`download`、`validate`) が `statistics.txt` と DFAST QC の結果から次の列を埋めます。

| 列 | 値 |
| --- | --- |
| `sequences`、`total_length`、`cds` | 配列数、総塩基長 (bp)、CDS 数 |
| `completeness`、`contamination` | CheckM の completeness と contamination (%) |
| `taxonomy` | ANI で最も近い基準株 (例: `Levilactobacillus brevis (ANI 97.67%, conclusive)`) |
| `qc_note` | 確認が必要な点: 指定した `organism` が taxonomy と異なる、またはゲノムサイズが想定範囲外 |

### ダウンロード形式

`--format` には次のうち 1 つ以上をカンマ区切りで指定します (デフォルトは `zip`)。
ファイルは `<outdir>/<batch_name>/` に、FASTA ファイルの名前 (`<name>`: `a.fna` や
`a.fna.gz` なら `a`) で保存されます (`--outdir`、デフォルトは `results`)。同じバッチで
同じ名前の FASTA ファイル (`genomes/a.fna` と `other/a.fna` など) の `COMPLETE` ジョブが
2 つ以上あるときは、ジョブ ID の先頭 8 文字を付けます (`a-407b696a`)。既にあるファイルは、
`--force` を付けるか、別のジョブのものでない限り再ダウンロードしません。

| 形式 | ファイル |
| --- | --- |
| `zip` | `<name>.outputs.zip` (全出力ファイル) |
| `all` | 全出力ファイルを `<name>/` に展開 |
| `ddbj` | `ddbj/*.ann`、`ddbj/*.fasta` (DDBJ 登録用ファイル) |
| `gbk`、`embl`、`gff`、`fna` | `genome.gbk`、`genome.embl`、`genome.gff`、`genome.fna` |
| `faa`、`cds`、`rna` | `protein.faa`、`cds.fna`、`rna.fna` |
| `stats`、`pseudo`、`record`、`log` | `statistics.txt`、`pseudogene_summary.tsv`、`ddbj_record.json`、`application.log` |
| `dqc` | `dqc_outputs/*` (DFAST QC の結果) |
| `amr`、`accessory` | `amr_summary.tsv`、`accessory_summary.tsv` (`modules` のヒットがある場合) |

### ddbj-validator

`validate` は `COMPLETE` の各ジョブについて DFAST レコード (DFAST ウェブサイト上で
編集できるアノテーション) を作成し (1 回のみ)、その MSS ファイルを
[ddbj-validator](https://www.ddbj.nig.ac.jp/) で検証します。レコード ID と
`error 0, warning 1 (ANN0470)` のようなサマリーを `record_id` 列と `validator` 列に
書き、エラーと警告を表示し、全ての指摘を `<outdir>/<batch_name>/<name>.ddbj_validator.tsv`
に書き出します。DDBJ への登録には全てのエラーの修正が必要です。検証済みのジョブは
`--force` を付けない限り飛ばします (ウェブサイトでレコードを編集した後などに使います)。

```sh
uv run dfast_batch.py validate batch.xlsx
uv run dfast_batch.py run batch.xlsx --format ddbj --validate
```

### ブック

| シート | 内容 |
| --- | --- |
| `genomes` | 入力。1 行 1 ゲノム: `file` (ブックからの相対パスで FASTA を指定)、`project_type`、`organism`、`strain`、`isolate`、`locus_tag_prefix`、完全長ゲノムと MAG 用の列、DDBJ メタデータの列。ゲノムのシートは複数置けます。`--sheet` で選びます (デフォルトは `genomes`) |
| `runs` | スクリプトが書き込む。1 行 1 ジョブ (前述) |
| `params` | 全ジョブ共通の DFAST Core パラメータ (`parameter`、`value`、`type`、`choices` など) |
| `settings` | `key` / `value` / `description`。`DFAST_TOKEN` にスクリプト用トークンを書けます (任意。前述) |
| `Instructions` | シートの説明と、見出しの色と記号の意味 |

`genomes` シートの見出しは、DDBJ の BioSample や DRA の Excel と同じ意味の色で
塗り分けています。色が見分けにくい人や白黒で印刷したときのために記号も付けています。
記号は列名に含まれないので、`file *` と `file` は同じ列です。

| 記号 | 色 | 列 |
| --- | --- | --- |
| `*` 必須 | 橙 | `file` |
| `**` どちらか必須 | 緑 | `strain` / `isolate`: DDBJ 登録には `strain` (MAG の場合は `isolate`) が必要 |
| `#` 推奨 | 黄 | `organism`、`locus_tag_prefix` と、DDBJ 登録に必要な項目 (DFAST の実行には不要): `bioproject`、`biosample`、`submitter`、`contact`、`email`、`institute`、`country`、`city`、`street`、`zip`、`reference`、`author`、`status`、`assembly_method`、`genome_coverage`、`sequencing_technology` |
| (なし) 任意 | 青 | それ以外。ゲノムの種類によって必要な列 (後述) も含む: `project_type`、`seq_names`、`seq_types`、`seq_topologies`、`metagenome_source`、`environmental_sample` |

凡例は見出しの上の行と `Instructions` シートにあります。見出しより上で、先頭のセルが
`#` で始まる行は読み込まないので、削除してもかまいません。見出しが 1 行目にある
ブックもそのまま使えます。
その行の `project_type` で必要なセルが空だと、セルが赤くなります。

決まった値しか使えない列 (`project_type`、`status`、`environmental_sample`、
`fix_origin` などのパラメータ列) はドロップダウンで選びます。次の列は形式の違う値を
受け付けません: `locus_tag_prefix` (英数字 3〜12 文字、先頭は英字)、`seq_types`、
`seq_topologies`、`bioproject` (`PRJ...`)、`biosample` (`SAM...`)、`hold_date`
(`YYYYMMDD`)、`genome_coverage` (`100x` など)。Excel が検査するのは入力した値だけで、
貼り付けた値や `init` が書き込んだ値は、そのセルを編集するまで検査されません。

`submit` は推奨項目が空のゲノムについて警告しますが、投入はします。DDBJ への
登録には `organism` と `strain` (MAG の場合は `isolate`) が必要です。
`locus_tag_prefix` がないと、locus tag は `LOCUS` で始まります。

#### ゲノムの種類 (`project_type`)

| `project_type` | ゲノム | 追加で必要な列 |
| --- | --- | --- |
| `wgs` または空 | ドラフトゲノム | `strain` |
| `gnm` | 完全長ゲノム | `strain`、`seq_names`、`seq_types`、`seq_topologies` |
| `mag-wgs` | ドラフトのメタゲノム由来ゲノム (MAG) | `isolate`、`metagenome_source` |
| `mag` | 完全長 MAG | `isolate`、`metagenome_source`、`seq_names`、`seq_types`、`seq_topologies` |

完全長ゲノムでは、FASTA ファイルの配列順に、配列ごとに 1 つずつ値をカンマ区切りで
指定します。`seq_names` は `Chromosome,pABC1` など、`seq_types` は `c` (染色体) または
`p` (プラスミド)、`seq_topologies` は `c` (環状) または `l` (線状) です。全ての配列が
そのまま残ります (`minimum_length` と `sort_sequence` は適用されません)。MAG では
`strain` はファイルに出力されず、`environmental_sample` が空なら `TRUE` になります。

`submit` はアップロード前に各ゲノムをチェックします。ジョブが失敗する原因になる
ゲノム (不明な `project_type`。完全長ゲノムで `seq_*` 列が空、値の数が FASTA ファイルの
配列数と違う、`seq_types` / `seq_topologies` の値が `c`、`p` / `c`、`l` 以外) は
投入せず、`INVALID` として `message` に理由を書きます。DDBJ 登録で必要なもの
(MAG で `isolate` がないなど) は警告しますが、投入はします。

#### よく使うパラメータのオプション

`submit`、`run`、`one` では、よく変えるパラメータを次のオプションで指定できます。
そのコマンドの全ゲノムに適用され、`params` シート (またはサーバーのデフォルト値) より
優先されます。ゲノムごとの列の値は、さらにその行のゲノムで優先されます。

| オプション | パラメータ |
| --- | --- |
| `--no-taxonomy-check` | `perform_taxonomy_check=false` (DFAST QC) |
| `--no-completeness-check` | `perform_completeness_check=false` (CheckM) |
| `--no-qc` | 上の 2 つとも |
| `--gtdb` | `perform_gtdb_taxonomy_assignment=true` |
| `--modules all`、`--modules amr,vf`、`--modules none` | `modules` (`all`: サーバーの全モジュール) |
| `--fix-origin` | `fix_origin=true` |
| `--cog`、`--hmm` | `enable_cdd=true`、`enable_hmm=true` |

その他のパラメータは `--param KEY=VALUE` (複数指定可、例: `--param genetic_code=4`) で
指定します。同じパラメータをオプションと `--param` の両方で指定するとエラーになります。

```sh
uv run dfast_batch.py run batch.xlsx --no-qc --modules all --format ddbj
```

#### ゲノムごとのパラメータ

DFAST Core のパラメータ名 (`fix_origin` など、`params` シートの任意のキー) の列を
作ると、その行のゲノムだけそのパラメータを設定できます。空のセルは `params`
シートの値になります。例えば `fix_origin` 列を追加して、バッチ中の完全長ゲノムだけ
`TRUE` にできます。

`modules` (付加的なアノテーション: `amr`、`vf`、`plasmid`、`mge`、`integron`、`defense`) の
ように複数の値をとるパラメータは、`params` シートでも genomes シートの列でも `amr,vf` の
ようにカンマ区切りで書きます (`all`、`none` も可)。

以前のバージョンで作ったブックは `genomes` シートにジョブの列がありました。
そのようなブックを最初に保存するときに、スクリプトがそれらの列を `runs` シートへ
移します。

## 終了コード

| コード | 意味 |
| --- | --- |
| 0 | すべて成功 |
| 1 | コマンドの処理が失敗した: ゲノムが `INVALID` / `NOT_SUBMITTED`、ダウンロード、ddbj-validator の検証、キャンセル、削除のいずれかの失敗、またはメッセージを出して止まった |
| 2 | 処理は成功したが、ジョブが `FAILED` (再投入されていない) か、ddbj-validator がエラーを報告した |

## ライセンス

Apache License 2.0 ([LICENSE](LICENSE) を参照)。
[ddbj-validator](https://github.com/ddbj/ddbj-validator) と同じです。
