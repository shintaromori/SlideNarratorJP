# 第三者ライセンス情報

SlideNarratorJP本体のライセンスは[MIT License](LICENSE)です。以下は`uv.lock`に記録された実行時依存ライブラリとビルドバックエンドについて、各プロジェクトがPyPIで公開する該当バージョンのライセンス情報を確認した一覧です。各ライブラリは別途インストールされ、それぞれのライセンスが適用されます。

| ライブラリ | ライセンス | 公式配布情報 |
| --- | --- | --- |
| lxml 6.2.1 | BSD-3-Clause | [lxml](https://pypi.org/project/lxml/6.2.1/) |
| python-pptx 1.0.2 | MIT | [python-pptx](https://pypi.org/project/python-pptx/1.0.2/) |
| requests 2.34.2 | Apache-2.0 | [requests](https://pypi.org/project/requests/2.34.2/) |
| certifi 2026.11.20 | MPL-2.0 | [certifi](https://pypi.org/project/certifi/2026.11.20/) |
| charset-normalizer 3.5.3 | MIT | [charset-normalizer](https://pypi.org/project/charset-normalizer/3.5.3/) |
| idna 3.22 | BSD-3-Clause | [idna](https://pypi.org/project/idna/3.22/) |
| Pillow 13.0.0 | MIT-CMU | [Pillow](https://pypi.org/project/Pillow/13.0.0/) |
| typing-extensions 4.16.0 | PSF-2.0 | [typing-extensions](https://pypi.org/project/typing-extensions/4.16.0/) |
| urllib3 2.8.1 | MIT | [urllib3](https://pypi.org/project/urllib3/2.8.1/) |
| XlsxWriter 3.3.7 | BSD-2-Clause | [XlsxWriter](https://pypi.org/project/XlsxWriter/3.3.7/) |
| uv-build 0.12.23（ビルド時） | MIT OR Apache-2.0 | [uv-build](https://pypi.org/project/uv-build/0.12.23/) |

uv-buildのバージョンはビルド時の要求範囲により変わる場合があります。配布物によっては、lxmlやPillowなどに追加のネイティブライブラリが同梱されます。依存パッケージやそのバイナリを再配布する場合は、各配布物に含まれるライセンスと通知も確認してください。

VOICEVOXとその音声ライブラリ、macOS標準の`say`とSamanthaは別途提供され、本体のMITライセンスとは別の利用条件が適用されます。[VOICEVOXの利用規約](https://voicevox.hiroshiba.jp/term/)、使用する話者の規約（[四国めたん等の音声ライブラリ利用規約](https://zunko.jp/con_ongen_kiyaku.html)）、[Appleのソフトウェア使用許諾契約](https://www.apple.com/legal/sla/)を確認してください。
