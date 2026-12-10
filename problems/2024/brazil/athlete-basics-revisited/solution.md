# 《Excel 选手基础再练》原题、翻译与解析

Brazilian Circuit of the Microsoft Excel World Championship 2024

Fundamentos de Um Atleta de Excel - Revisitado (Excel Athlete Basics - Revisited) - Opening Round

2024 年微软 Excel 世界锦标赛巴西赛区 · 开幕轮

出题人（Case Author） [Klinsmann Langhanz](https://www.linkedin.com/in/klinsmann-langhanz/)

每关共用一道题干。逐题表保留工作簿里的原始输入，并列出推导和答案。表中的「关内顺序」方便按网页关卡从上往下填写，Excel 题号沿用原工作簿。

## 比赛说明（Instructions）

### 英文原文

> FMWC Brasil welcomes all participants in this Opening Round! May this be the beginning of a great project for the Brazilian community!
>
> This challenge is called "Excel Athlete Basics - Revisited" and will ask participants in a simple and gradual way to apply the basic concepts of Excel to solve the questions.
>
> Levels 1 to 7
> For all levels, the participant must demonstrate that they know the basic Excel skills for everyday use, such as text manipulation, mathematical operations, criteria validations and construction of logical reasoning in general.
>
> Levels 6 and 7
> To answer Levels 6 and 7, it will be necessary to consult the support worksheet "Map."
>
> Bonus Questions
> The Bonus Questions can be answered at any time and can be a great way to boost your score.

### 中文翻译

FMWC 巴西团队欢迎所有参加开幕轮的选手！希望这是巴西社群一个精彩项目的开端。

本场挑战名为《Excel 选手基础再练》。各关会循序渐进地要求选手运用 Excel 的基本概念来解题。

**第 1 至第 7 关。** 选手需要展现日常使用 Excel 的基础技能，包括文本处理、数学运算、条件检验及逻辑推理。

**第 6、7 关。** 解题时需要查阅辅助工作表 Map。

**加分题。** 可以随时作答，答对后可提高总分。

全卷有 130 道正题和 5 道加分题，正题 1,000 分，加分题 250 分。公式中的单元格地址对应原工作簿。使用 TEXTSPLIT 的公式适用于支持该函数的 Excel 版本，例如 Microsoft 365 或 Excel 2024。

## Level 1｜从左边截取字符（第 1–10 题）

原题难度 Very Easy（很简单）。本关 10 题，每题 4 分。

### 英文原题与中文翻译

| 英文原题及提示 | 中文翻译 |
| --- | --- |
| For this first question we want to extract a certain number of characters of a word, starting from the left, as requested. | 这一关要求按指定数量，从单词的左边开始截取字符。 |
| What are the first characters according to the given Word and the number of Characters requested? | 给定一个单词和要截取的字符数，应取出开头的哪些字符？ |
| In Example1 we have the word "FILTRO" where we need to extract the first 3 characters, generating the answer "FIL". | 例题 1 给出 FILTRO，取左边 3 个字符，得到 FIL。 |
| The answer to Question 1 starts with Q, R or S. | 第 1 题答案以 Q、R、S 中的一个字母开头。 |
| The answer to Question 2 starts with N, O or P. | 第 2 题答案以 N、O、P 中的一个字母开头。 |
| The answer to Question 3 starts with L, M or N. | 第 3 题答案以 L、M、N 中的一个字母开头。 |

### 解题方法与例题

用 LEFT 取出左侧指定数量的字符。按原文字面截取，保留原有大小写和重音。

| 原题例题 | Word 单词 | Characters 字符数 | 推导 | 答案 |
| --- | --- | --- | --- | --- |
| Example1 | FILTRO | 3 | 取前 3 个字符 | FIL |

在 `Case!E53` 输入以下公式，向下填到 `E62`。

```excel
=LEFT(G53,I53)
```

### 逐题原始数据与解析

| Excel 题号 | 关内顺序 | Word 单词 | Characters 字符数 | 推导 | 答案 |
| --- | --- | --- | --- | --- | --- |
| 1 | 1 | SOMA | 2 | 取前 2 个字符 | SO |
| 2 | 2 | PROCX | 2 | 取前 2 个字符 | PR |
| 3 | 3 | MÉDIA | 1 | 取前 1 个字符 | M |
| 4 | 4 | ARRED | 4 | 取前 4 个字符 | ARRE |
| 5 | 5 | DESLOC | 3 | 取前 3 个字符 | DES |
| 6 | 6 | INDIRETO | 4 | 取前 4 个字符 | INDI |
| 7 | 7 | SES | 2 | 取前 2 个字符 | SE |
| 8 | 8 | HOJE | 4 | 取前 4 个字符 | HOJE |
| 9 | 9 | ALEATÓRIO | 2 | 取前 2 个字符 | AL |
| 10 | 10 | FIMMÊS | 1 | 取前 1 个字符 | F |

## Level 2｜求最大两项之和（第 11–30 题）

原题难度 Mid-Easy（较简单）。本关 20 题，每题 4 分。

### 英文原题与中文翻译

| 英文原题及提示 | 中文翻译 |
| --- | --- |
| For each question we have ten numbers in the "Numbers" text field. What is the sum of the two largest numbers presented? | 每小题的 Numbers 文本字段中有 10 个数。最大的两个数相加等于多少？ |
| In Example2, the two largest numbers are 90 and 70, so their sum is 160. | 例题 2 最大的两个数是 90 和 70，所以和为 160。 |
| The answer to Question 11 is between 140 and 160. | 第 11 题答案在 140 到 160 之间。 |
| The answer to Question 12 is between 160 and 180. | 第 12 题答案在 160 到 180 之间。 |
| The answer to Question 13 is between 190 and 210. | 第 13 题答案在 190 到 210 之间。 |

### 解题方法与例题

按“空格、连字符、空格”拆出 10 项，再把文本转成数字，用 LARGE 取第一大和第二大并相加。最大值出现两次时，两次都计入。

| 原题例题 | Numbers 数字文本 | 推导 | 答案 |
| --- | --- | --- | --- |
| Example2 | 41 - 33 - 90 - 70 - 44 - 20 - 44 - 19 - 50 - 53 | 90 + 70 | 160 |

在 `Case!E77` 输入以下公式，向下填到 `E96`。

```excel
=LET(nums,--TEXTSPLIT(G77," - "),LARGE(nums,1)+LARGE(nums,2))
```

### 逐题原始数据与解析

| Excel 题号 | 关内顺序 | Numbers 数字文本 | 推导 | 答案 |
| --- | --- | --- | --- | --- |
| 11 | 1 | 72 - 48 - 15 - 22 - 19 - 26 - 71 - 32 - 30 - 74 | 74 + 72 | 146 |
| 12 | 2 | 11 - 21 - 30 - 74 - 54 - 37 - 34 - 71 - 24 - 89 | 89 + 74 | 163 |
| 13 | 3 | 19 - 43 - 97 - 51 - 27 - 45 - 18 - 97 - 39 - 17 | 97 + 97 | 194 |
| 14 | 4 | 63 - 62 - 32 - 45 - 63 - 74 - 87 - 80 - 56 - 50 | 87 + 80 | 167 |
| 15 | 5 | 17 - 63 - 62 - 14 - 76 - 55 - 87 - 65 - 83 - 63 | 87 + 83 | 170 |
| 16 | 6 | 35 - 79 - 76 - 38 - 66 - 89 - 22 - 14 - 79 - 34 | 89 + 79 | 168 |
| 17 | 7 | 26 - 76 - 36 - 56 - 90 - 68 - 39 - 62 - 29 - 13 | 90 + 76 | 166 |
| 18 | 8 | 11 - 79 - 14 - 14 - 64 - 58 - 32 - 97 - 63 - 29 | 97 + 79 | 176 |
| 19 | 9 | 85 - 24 - 43 - 76 - 81 - 54 - 10 - 74 - 53 - 40 | 85 + 81 | 166 |
| 20 | 10 | 54 - 35 - 98 - 99 - 58 - 94 - 37 - 59 - 56 - 83 | 99 + 98 | 197 |
| 21 | 11 | 61 - 67 - 91 - 89 - 34 - 10 - 37 - 90 - 86 - 90 | 91 + 90 | 181 |
| 22 | 12 | 28 - 16 - 17 - 59 - 53 - 99 - 83 - 47 - 85 - 99 | 99 + 99 | 198 |
| 23 | 13 | 63 - 96 - 88 - 85 - 13 - 66 - 16 - 66 - 29 - 84 | 96 + 88 | 184 |
| 24 | 14 | 11 - 76 - 74 - 93 - 14 - 33 - 96 - 46 - 74 - 32 | 96 + 93 | 189 |
| 25 | 15 | 86 - 42 - 99 - 62 - 19 - 76 - 18 - 68 - 58 - 94 | 99 + 94 | 193 |
| 26 | 16 | 45 - 90 - 99 - 14 - 78 - 84 - 87 - 82 - 60 - 35 | 99 + 90 | 189 |
| 27 | 17 | 18 - 17 - 38 - 61 - 81 - 41 - 77 - 56 - 65 - 61 | 81 + 77 | 158 |
| 28 | 18 | 89 - 32 - 80 - 60 - 99 - 41 - 55 - 95 - 43 - 21 | 99 + 95 | 194 |
| 29 | 19 | 71 - 46 - 25 - 64 - 27 - 17 - 76 - 82 - 21 - 32 | 82 + 76 | 158 |
| 30 | 20 | 94 - 57 - 52 - 53 - 66 - 20 - 85 - 74 - 17 - 87 | 94 + 87 | 181 |

## Level 3｜把列字母转换为列号（第 31–50 题）

原题难度 Mid-Easy（较简单）。本关 20 题，每题 6 分。

### 英文原题与中文翻译

| 英文原题及提示 | 中文翻译 |
| --- | --- |
| What is the column number corresponding to each Reference below? (where "A"=1, "B"=2, "C"=3, "D"=4, etc.) | 下列各单元格地址对应的列号是多少？A=1、B=2、C=3、D=4，依此类推。 |
| In Example3 we have the Reference "E19", whose column is "E" and, therefore, the number of this column is 5. | 例题 3 的地址为 E19，位于 E 列，所以列号是 5。 |
| The answer to Question 31 is between 1 and 11. | 第 31 题答案在 1 到 11 之间。 |
| The answer to Question 32 is between 17 and 27. | 第 32 题答案在 17 到 27 之间。 |
| The answer to Question 33 is between 25 and 35. | 第 33 题答案在 25 到 35 之间。 |

### 解题方法与例题

INDIRECT 将地址文本转成单元格引用，COLUMN 返回该引用的列号。例如 Z=26、AA=27、AB=28。

| 原题例题 | Reference 单元格地址 | 推导 | 答案 |
| --- | --- | --- | --- |
| Example3 | E19 | E 列 → 5 | 5 |

在 `Case!E111` 输入以下公式，向下填到 `E130`。

```excel
=COLUMN(INDIRECT(G111))
```

### 逐题原始数据与解析

| Excel 题号 | 关内顺序 | Reference 单元格地址 | 推导 | 答案 |
| --- | --- | --- | --- | --- |
| 31 | 1 | F10 | F 列 → 6 | 6 |
| 32 | 2 | Z5 | Z 列 → 26 | 26 |
| 33 | 3 | AB13 | AB 列 → 28 | 28 |
| 34 | 4 | J24 | J 列 → 10 | 10 |
| 35 | 5 | AJ20 | AJ 列 → 36 | 36 |
| 36 | 6 | Y23 | Y 列 → 25 | 25 |
| 37 | 7 | C22 | C 列 → 3 | 3 |
| 38 | 8 | U59 | U 列 → 21 | 21 |
| 39 | 9 | AB33 | AB 列 → 28 | 28 |
| 40 | 10 | Y16 | Y 列 → 25 | 25 |
| 41 | 11 | AC16 | AC 列 → 29 | 29 |
| 42 | 12 | O38 | O 列 → 15 | 15 |
| 43 | 13 | AF56 | AF 列 → 32 | 32 |
| 44 | 14 | F1 | F 列 → 6 | 6 |
| 45 | 15 | D3 | D 列 → 4 | 4 |
| 46 | 16 | T26 | T 列 → 20 | 20 |
| 47 | 17 | B16 | B 列 → 2 | 2 |
| 48 | 18 | H35 | H 列 → 8 | 8 |
| 49 | 19 | G17 | G 列 → 7 | 7 |
| 50 | 20 | Y58 | Y 列 → 25 | 25 |

## Level 4｜数指定字符出现的次数（第 51–70 题）

原题难度 Mid-Easy（较简单）。本关 20 题，每题 7 分。

### 英文原题与中文翻译

| 英文原题及提示 | 中文翻译 |
| --- | --- |
| For each question below, how many times does the requested "Character" appear in the provided "Text String"? | 每小题给出一个目标字符和一段文本。目标字符在给定文本中出现了几次？ |
| In Example4 we have that the character "J" appears twice in the text string, therefore the answer is 2. | 例题 4 中，字符 J 出现了两次，所以答案是 2。 |
| The answer to Question 31 is odd. | 第 31 题答案是奇数。 |
| The answer to Question 32 is even. | 第 32 题答案是偶数。 |
| The answer to Question 33 is odd. | 第 33 题答案是奇数。 |

原题的三条提示把题号写成了 31、32、33。本关实际从第 51 题开始，第 51–53 题的答案 5、6、3 正好对应奇、偶、奇。

### 解题方法与例题

用 SUBSTITUTE 把目标字符全部替换为空，再用原长度减去替换后的长度。本关目标都只有一个字符，长度差就是次数。下表的位置从 1 开始数。

| 原题例题 | Character 目标字符 | Text String 文本 | 推导 | 答案 |
| --- | --- | --- | --- | --- |
| Example4 | J | CEFAIHAFBAJICDFGEBGCJDCCIHGFBEEFCCEEHEGGBKACKKGFBA | 命中位置 11, 21 | 2 |

在 `Case!E147` 输入以下公式，向下填到 `E166`。

```excel
=LEN(I147)-LEN(SUBSTITUTE(I147,G147,""))
```

### 逐题原始数据与解析

| Excel 题号 | 关内顺序 | Character 目标字符 | Text String 文本 | 推导 | 答案 |
| --- | --- | --- | --- | --- | --- |
| 51 | 1 | G | HGBDIBBHACGJFKJFBAGCJDFJCAJGKBBKADAJECJFBJEIEHEGJC | 命中位置 2, 11, 19, 28, 48 | 5 |
| 52 | 2 | B | DAIAACHBJIGDEJFEBDJEGKHFIHBJDEACGBHCDGJDIIJGFKBBAC | 命中位置 8, 17, 27, 34, 47, 48 | 6 |
| 53 | 3 | E | CEIHDCCJBIJFBFFKKHEBABIDFABHJDFHDGKJGKCICGEFCCICBJ | 命中位置 2, 19, 43 | 3 |
| 54 | 4 | E | BCKKGJBCAJDKCABEJDBFKDBBBJGAEBECDKHBAAACJGFDIBBHGD | 命中位置 16, 29, 31 | 3 |
| 55 | 5 | J | JHGBGGDCCFICIKKHHEDAEDIBDICIBFCCKBBGEDIICFEIDIGHJD | 命中位置 1, 49 | 2 |
| 56 | 6 | J | FAFAIFEIGKGDHBBGGBGJJIDHHAGHEHDFCGJECAAKEHDHKIGJBH | 命中位置 20, 21, 35, 48 | 4 |
| 57 | 7 | H | GEHHBIFCIHKJKDJJCECDKHCCGDFFHFAEGCKHEAFBEFGEIIGJHB | 命中位置 3, 4, 10, 22, 29, 36, 49 | 7 |
| 58 | 8 | F | HJIIHDABDIFHHJECDKFGKFJHDIGBBJIJBJCJHAEFKGFFHAGFCC | 命中位置 11, 19, 22, 40, 43, 44, 48 | 7 |
| 59 | 9 | B | JEIAGFJKHDCKKCFHJDFCBHFFAAGAKHCJFFIJBJAGAHIDKIFKGC | 命中位置 21, 37 | 2 |
| 60 | 10 | D | DCCAIDHIKDDGKJIHFDDDFBHJBFIJAJJKKEJBKJDGFCFEECIBEA | 命中位置 1, 6, 10, 11, 18, 19, 20, 39 | 8 |
| 61 | 11 | D | JEAJJKHDBFBEIGAIGEHFKBBFJAEFGBHHFFGFGACCEBDICFBIFH | 命中位置 8, 43 | 2 |
| 62 | 12 | A | CHJJEFGBFKJKBDGEKIJEHGIAJEEFGAEHGIHAIFJFGCIAIJHDDH | 命中位置 24, 30, 36, 44 | 4 |
| 63 | 13 | K | DHEDGGHKBEDJCAKBFKFFIECIJKDIICAGDIKGBGDAHHCEKFIFEB | 命中位置 8, 15, 18, 26, 35, 45 | 6 |
| 64 | 14 | H | HIKCHKAIADDGACADHGIHHEAJKDGJJIDCKAEBAHGHDAKEFJHHAG | 命中位置 1, 5, 17, 20, 21, 38, 40, 47, 48 | 9 |
| 65 | 15 | G | EJIJAGFJGIEAAHIGFIFHGKKCCIAFHHCJJCCGFGFFBCIKBIABBJ | 命中位置 6, 9, 16, 21, 36, 38 | 6 |
| 66 | 16 | F | GGEFAJKHHDBEIAEDAGEFCBIAFGHGBKBADFAJBHAFAJJCKFCAIC | 命中位置 4, 20, 25, 34, 40, 46 | 6 |
| 67 | 17 | A | IBDFAJFKCEEEEKKGAFJCHEIFGCIGFABKBFHJKGHJGGHGHBIKBC | 命中位置 5, 17, 30 | 3 |
| 68 | 18 | F | BDBCFHJKJDGKAJBICBBHIFEKGHKICDBCGDGKCIEAGFDFIBJHJJ | 命中位置 5, 22, 42, 44 | 4 |
| 69 | 19 | D | JBBIJHKCCIDFCDKIDIBEDGIDBJKBJHIFKFAHIJFHBKCCCBDEHF | 命中位置 11, 14, 17, 21, 24, 47 | 6 |
| 70 | 20 | F | FIIGJEEJAAHHCACDJBGIJBBEIFDHBGFJEBCHCAAEEEEBEAJDIB | 命中位置 1, 26, 31 | 3 |

## Level 5｜给指定数字的所有出现项求和（第 71–90 题）

原题难度 Mid-Easy（较简单）。本关 20 题，每题 8 分。

### 英文原题与中文翻译

| 英文原题及提示 | 中文翻译 |
| --- | --- |
| For each question below, perform a sum on the "Numeric Chain" presented, but only for the "Number" presented. | 针对下列各题，在给出的数字串中，只对等于指定数字的项求和。 |
| What is the value of this sum? | 这个和是多少？ |
| In Example5, we add together the occurences of only the the number "7." After doing that [7 + 7 + 7 + 7 + 7 + 7] we have 42 as the answer. | 例题 5 只把出现的数字 7 加起来。7 + 7 + 7 + 7 + 7 + 7 的结果是 42。 |
| The answer to Question 71 is even. | 第 71 题答案是偶数。 |
| The answer to Question 72 is even. | 第 72 题答案是偶数。 |
| The answer to Question 73 is odd. | 第 73 题答案是奇数。 |

### 解题方法与例题

按分号拆出各项，将命中指定数字的项记为 1。命中次数乘以指定数字，就得到所有命中项的和。

| 原题例题 | Number 指定数字 | Numeric Chain 数字串 | 推导 | 答案 |
| --- | --- | --- | --- | --- |
| Example5 | 7 | 7;9;4;1;8;7;1;1;6;2;5;5;1;1;1;9;2;6;6;7;8;2;3;7;5;9;4;1;3;1;9;9;3;6;1;7;7;5;8;3;4;3;6;6;8 | 7 × 6 次 | 42 |

在 `Case!E182` 输入以下公式，向下填到 `E201`。

```excel
=G182*SUM(--(--TEXTSPLIT(I182,";")=G182))
```

### 逐题原始数据与解析

| Excel 题号 | 关内顺序 | Number 指定数字 | Numeric Chain 数字串 | 推导 | 答案 |
| --- | --- | --- | --- | --- | --- |
| 71 | 1 | 4 | 4;2;3;2;3;1;9;7;5;5;4;4;3;5;8;8;7;6;8;2;9;8;6;4;3;1;9;6;2;4;1;6;1;6;7;3;1;6;1;4;1;8;4;3;6 | 4 × 7 次 | 28 |
| 72 | 2 | 2 | 8;4;7;8;1;8;1;9;1;3;7;8;3;2;1;7;4;7;9;7;4;6;3;2;3;8;1;9;2;6;3;1;3;6;8;5;3;4;6;6;7;9;4;5;5 | 2 × 3 次 | 6 |
| 73 | 3 | 9 | 2;1;5;8;3;2;1;8;1;5;8;5;9;5;8;8;1;2;9;7;8;9;5;7;2;2;6;3;9;7;7;6;1;7;7;8;6;9;5;3;7;5;3;6;3 | 9 × 5 次 | 45 |
| 74 | 4 | 3 | 2;5;1;6;7;5;1;1;5;3;9;1;5;3;3;1;3;8;9;9;9;6;2;8;1;5;2;3;4;3;9;9;3;8;4;1;4;6;7;1;6;5;8;7;4 | 3 × 7 次 | 21 |
| 75 | 5 | 4 | 6;6;5;7;9;7;3;6;5;3;5;5;4;2;4;8;4;4;4;5;1;3;6;9;4;5;9;9;7;1;9;5;4;4;1;8;3;2;5;2;5;7;6;8;7 | 4 × 8 次 | 32 |
| 76 | 6 | 5 | 7;6;7;2;4;8;2;7;6;8;7;5;5;3;1;9;5;3;7;9;6;3;3;7;1;7;1;9;7;9;3;7;4;8;3;5;6;8;8;7;2;4;9;1;1 | 5 × 4 次 | 20 |
| 77 | 7 | 8 | 4;2;7;3;8;8;8;3;3;3;8;5;5;5;2;1;7;5;6;3;9;5;2;4;8;9;6;5;2;2;4;3;1;1;8;2;7;4;1;7;4;6;9;5;2 | 8 × 6 次 | 48 |
| 78 | 8 | 9 | 7;9;4;7;6;9;7;4;9;4;3;5;8;4;3;6;3;5;9;1;7;1;9;2;8;2;5;6;4;2;3;1;6;2;7;7;4;6;5;3;2;1;2;5;4 | 9 × 5 次 | 45 |
| 79 | 9 | 4 | 4;7;5;4;1;5;9;6;1;7;2;7;1;9;1;2;5;3;4;9;5;1;3;8;6;5;8;2;3;6;9;6;6;7;8;9;1;6;1;5;1;9;4;3;5 | 4 × 4 次 | 16 |
| 80 | 10 | 5 | 9;5;9;5;6;2;9;5;5;4;7;4;4;3;2;4;5;6;6;8;5;9;8;7;8;5;3;7;6;5;6;8;7;5;2;1;8;6;5;4;8;4;1;1;6 | 5 × 10 次 | 50 |
| 81 | 11 | 1 | 1;9;7;2;2;8;3;7;6;4;8;4;4;1;2;5;1;7;3;6;2;9;2;1;4;9;2;7;3;6;7;2;9;9;2;5;6;2;8;1;6;3;7;9;5 | 1 × 5 次 | 5 |
| 82 | 12 | 6 | 2;7;4;5;8;2;1;1;7;2;7;5;4;3;3;9;1;3;2;3;1;2;9;2;8;4;9;9;5;8;7;3;1;1;3;8;3;9;1;7;5;2;1;1;6 | 6 × 1 次 | 6 |
| 83 | 13 | 3 | 6;4;6;6;7;5;2;3;3;7;8;2;3;6;2;7;1;9;2;8;8;5;8;1;8;3;7;1;2;6;7;1;9;1;6;5;5;5;1;3;5;5;3;3;5 | 3 × 7 次 | 21 |
| 84 | 14 | 5 | 5;7;3;1;7;8;9;7;1;6;8;3;2;8;9;7;9;9;4;6;1;7;4;3;6;3;8;6;5;6;5;3;8;4;3;6;1;2;2;9;7;2;5;5;5 | 5 × 6 次 | 30 |
| 85 | 15 | 3 | 1;2;8;9;2;7;3;9;6;2;5;7;6;3;7;4;5;9;5;4;8;3;6;2;9;9;3;6;8;4;3;5;9;9;9;3;6;2;1;9;4;5;4;7;8 | 3 × 6 次 | 18 |
| 86 | 16 | 8 | 2;1;9;8;6;8;2;2;1;3;3;1;6;7;7;4;2;1;9;9;2;8;5;9;3;6;1;5;6;8;1;3;8;5;8;2;7;4;9;7;2;6;5;8;5 | 8 × 7 次 | 56 |
| 87 | 17 | 2 | 7;8;9;3;2;5;4;8;5;5;3;9;8;5;1;6;5;2;2;9;8;8;4;6;7;7;4;7;5;6;1;2;3;7;7;9;7;3;6;7;2;6;6;7;6 | 2 × 5 次 | 10 |
| 88 | 18 | 4 | 5;2;1;3;2;4;7;6;1;9;5;5;4;2;8;9;9;6;2;9;9;9;8;2;3;4;6;1;6;1;9;3;9;5;7;1;5;8;1;5;5;4;5;3;6 | 4 × 4 次 | 16 |
| 89 | 19 | 4 | 1;5;6;5;3;4;8;3;2;9;2;8;7;5;3;4;6;9;5;8;7;6;8;7;8;1;4;6;8;5;7;2;3;2;9;5;3;7;4;9;2;4;7;4;8 | 4 × 6 次 | 24 |
| 90 | 20 | 7 | 6;7;5;4;8;4;4;8;5;7;8;1;4;2;8;3;4;4;3;9;9;8;9;6;1;8;5;6;9;3;1;4;1;6;3;1;5;8;5;4;8;9;2;1;9 | 7 × 2 次 | 14 |

## Level 6｜按地址从地图取值（第 91–110 题）

原题难度 Mid-Easy（较简单）。本关 20 题，每题 10 分。

### 英文原题与中文翻译

| 英文原题及提示 | 中文翻译 |
| --- | --- |
| For this question, use the "Map" worksheet as support. | 本关请使用辅助工作表 Map。 |
| For each "Location" provided, what is the value corresponding to this address in the "Map" worksheet? | 每小题会给出一个位置。这个地址在 Map 工作表里对应的值是多少？ |
| In Example6 we have the location of cell Q4. | 例题 6 给出的位置为 Q4。 |
| In the "Map" worksheet, the value in cell Q4 is 1, therefore the answer is 1. | Map 中 Q4 的值是 1，所以答案为 1。 |
| The answer to Question 91 is odd. | 第 91 题答案是奇数。 |
| The answer to Question 92 is odd. | 第 92 题答案是奇数。 |
| The answer to Question 93 is even. | 第 93 题答案是偶数。 |

### 解题方法与例题

把输入地址和工作表前缀 "Map!" 拼接，用 INDIRECT 读取该地址的单元格值。附录保留了地图的原始坐标。

| 原题例题 | Location 位置 | 推导 | 答案 |
| --- | --- | --- | --- |
| Example6 | Q4 | 读取 Map!Q4 | 1 |

在 `Case!E218` 输入以下公式，向下填到 `E237`。

```excel
=INDIRECT("Map!"&G218)
```

### 逐题原始数据与解析

| Excel 题号 | 关内顺序 | Location 位置 | 推导 | 答案 |
| --- | --- | --- | --- | --- |
| 91 | 1 | D8 | 读取 Map!D8 | 9 |
| 92 | 2 | U3 | 读取 Map!U3 | 1 |
| 93 | 3 | T9 | 读取 Map!T9 | 8 |
| 94 | 4 | T16 | 读取 Map!T16 | 7 |
| 95 | 5 | AA10 | 读取 Map!AA10 | 1 |
| 96 | 6 | M3 | 读取 Map!M3 | 4 |
| 97 | 7 | X12 | 读取 Map!X12 | 9 |
| 98 | 8 | W18 | 读取 Map!W18 | 7 |
| 99 | 9 | AC2 | 读取 Map!AC2 | 7 |
| 100 | 10 | G3 | 读取 Map!G3 | 8 |
| 101 | 11 | J3 | 读取 Map!J3 | 7 |
| 102 | 12 | C11 | 读取 Map!C11 | 5 |
| 103 | 13 | AD19 | 读取 Map!AD19 | 3 |
| 104 | 14 | M2 | 读取 Map!M2 | 2 |
| 105 | 15 | J10 | 读取 Map!J10 | 1 |
| 106 | 16 | M9 | 读取 Map!M9 | 6 |
| 107 | 17 | E3 | 读取 Map!E3 | 6 |
| 108 | 18 | U14 | 读取 Map!U14 | 6 |
| 109 | 19 | F6 | 读取 Map!F6 | 3 |
| 110 | 20 | Z19 | 读取 Map!Z19 | 3 |

## Level 7｜读取地图中上方或下方一格的值（第 111–130 题）

原题难度 Medium（中等）。本关 20 题，每题 13 分。

### 英文原题与中文翻译

| 英文原题及提示 | 中文翻译 |
| --- | --- |
| For this question, use the "Map" worksheet as support. | 本关请使用辅助工作表 Map。 |
| Use the same rationale as Level 6, however now we want to know the value of the cell Above or Below according to the "Direction" from the "Reference" provided. | 沿用第 6 关的查找方法，从给定地址出发，按方向读取其上方或下方一格的值。 |
| In Example 7 we have the location of cell U19 to be checked in the "Map" worksheet. | 例题 7 需要先到 Map 工作表找到 U19。 |
| As requested, the cell above cell U19 is cell U18. The value present in cell U18 is 1. | 按要求取 U19 上面一格 U18，其中的值是 1，所以答案为 1。 |
| The answer to Question 111 is even. | 第 111 题答案是偶数。 |
| The answer to Question 112 is odd. | 第 112 题答案是奇数。 |
| The answer to Question 113 is odd. | 第 113 题答案是奇数。 |

### 解题方法与例题

Above 表示往上一行，Below 表示往下一行，列保持不变。OFFSET 的行偏移分别取 −1 或 +1，列偏移取 0。

| 原题例题 | Reference 起点 | Direction 方向 | 推导 | 答案 |
| --- | --- | --- | --- | --- |
| Exemplo7 | U19 | Above | 读取 Map!U18 | 1 |

在 `Case!E254` 输入以下公式，向下填到 `E273`。

```excel
=OFFSET(INDIRECT("Map!"&G254),IF(I254="Above",-1,1),0)
```

### 逐题原始数据与解析

| Excel 题号 | 关内顺序 | Reference 起点 | Direction 方向 | 推导 | 答案 |
| --- | --- | --- | --- | --- | --- |
| 111 | 1 | M9 | Below | 读取 Map!M10 | 6 |
| 112 | 2 | Y8 | Above | 读取 Map!Y7 | 5 |
| 113 | 3 | G3 | Above | 读取 Map!G2 | 3 |
| 114 | 4 | V16 | Above | 读取 Map!V15 | 7 |
| 115 | 5 | B15 | Below | 读取 Map!B16 | 7 |
| 116 | 6 | C7 | Below | 读取 Map!C8 | 1 |
| 117 | 7 | Y13 | Above | 读取 Map!Y12 | 2 |
| 118 | 8 | I11 | Above | 读取 Map!I10 | 7 |
| 119 | 9 | S19 | Above | 读取 Map!S18 | 3 |
| 120 | 10 | U6 | Above | 读取 Map!U5 | 2 |
| 121 | 11 | E6 | Above | 读取 Map!E5 | 4 |
| 122 | 12 | E16 | Below | 读取 Map!E17 | 8 |
| 123 | 13 | AC11 | Above | 读取 Map!AC10 | 7 |
| 124 | 14 | Z19 | Below | 读取 Map!Z20 | 8 |
| 125 | 15 | B10 | Above | 读取 Map!B9 | 7 |
| 126 | 16 | Q11 | Below | 读取 Map!Q12 | 5 |
| 127 | 17 | AE6 | Above | 读取 Map!AE5 | 3 |
| 128 | 18 | AA10 | Below | 读取 Map!AA11 | 5 |
| 129 | 19 | AE13 | Below | 读取 Map!AE14 | 9 |
| 130 | 20 | B19 | Below | 读取 Map!B20 | 5 |

## Bonus Questions｜加分题原题、翻译与解析

### Bonus 1（30 分）

> Regarding questions 01 to 10, how many times does the unaccented letter "E" appear in your answers? Example 1 should not be considered.

**中文翻译**　第 1–10 题的答案中，不带重音的字母 E 共出现几次？排除例题 1。

**解析**　逐个检查第 1–10 题的结果。第 4 题的 ARRE、第 5 题的 DES、第 7 题的 SE、第 8 题的 HOJE各有一个 E，合计 **4**。

在 `Case!E32` 输入下列公式。前 3 道先填好对应关卡的正题答案。

```excel
=SUMPRODUCT(LEN(E53:E62)-LEN(SUBSTITUTE(E53:E62,"E","")))
```

### Bonus 2（40 分）

> Regarding questions 11 to 30, which question number has the highest value answer? Example 2 should not be considered.

**中文翻译**　第 11–30 题中，哪道题的答案数值最大？排除例题 2。

**解析**　第 22 题的两个最大项都是 99，答案是 198，为本关最高。本题要求填写 Excel 题号 **22**。

在 `Case!E33` 输入下列公式。前 3 道先填好对应关卡的正题答案。

```excel
=INDEX(B77:B96,MATCH(MAX(E77:E96),E77:E96,0))
```

### Bonus 3（50 分）

> Among the Level 3 answers, excluding Example 3, what is the result of multiplying the largest even answer by the smallest odd answer?

**中文翻译**　第 3 关的答案中，最大的偶数乘以最小的奇数等于多少？排除例题 3。

**解析**　按能否被 2 整除筛选。最大偶数是 36，最小奇数是 3，所以 36 × 3 = **108**。

在 `Case!E34` 输入下列公式。前 3 道先填好对应关卡的正题答案。

```excel
=LET(ans,E111:E130,MAX(FILTER(ans,MOD(ans,2)=0))*MIN(FILTER(ans,MOD(ans,2)=1)))
```

### Bonus 4（60 分）

> How many times does the most frequent number appear in the "Map" spreadsheet?

**中文翻译**　Map 工作表中，出现频率最高的数字出现了多少次？

**解析**　统计地图内 1 到 9 的频次。数字 8 出现最多，本题要求填它的出现次数 **81**。

在 `Case!E35` 输入下列公式。

```excel
=COUNTIF(Map!B2:AF20,MODE.SNGL(Map!B2:AF20))
```

### Bonus 5（70 分）

> How many "Pink" cells are present in the "Map" spreadsheet? Disregard the legend cell.

**中文翻译**　Map 工作表中有多少个粉色单元格？排除图例色块。

**解析**　只检查地图区域 B2:AF20，逐格比较填充色和 AH2 的色样。其中粉色 434 格、黄色 82 格、蓝色 73 格，共 589 格。答案为 **434**。

Excel 的 COUNTIF 无法读取填充色。要用单元格公式计算，可以在同一工作簿的 VBA 编辑器中插入标准模块，加入下列自定义函数。Mac 版 Excel 可按 Fn + Option + F11 打开编辑器。

```vb
Public Function CountFillColor(cells As Range, sample As Range) As Long
    Dim cell As Range
    Dim targetColor As Long

    targetColor = sample.Interior.Color
    For Each cell In cells.Cells
        If cell.Interior.Color = targetColor Then
            CountFillColor = CountFillColor + 1
        End If
    Next cell
End Function
```

回到题目页输入下面的公式。需要保存 VBA 时，将工作簿另存为 .xlsm。

```excel
=CountFillColor(Map!B2:AF20,Map!AH2)
```

## 附录｜Map 地图原始数据

原表地图区域为 B2:AF20，分为左右两张表展示，行列坐标沿用 Excel。每格用「数字/底色」表示。例如 `9/P` 表示数字为 9、填充为粉色。P 是 Pink（粉色），Y 是 Yellow（黄色），B 是 Blue（蓝色）。原表的图例色块分别在 AH2、AH3、AH4，标签在 AI2、AI3、AI4。

### B–Q 列

| 行号 | B | C | D | E | F | G | H | I | J | K | L | M | N | O | P | Q |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| 2 | 9/P | 6/P | 9/P | 7/P | 5/P | 3/P | 8/P | 5/B | 6/B | 7/B | 5/P | 2/P | 7/P | 7/P | 9/P | 1/P |
| 3 | 3/P | 2/Y | 2/P | 6/Y | 1/P | 8/P | 8/P | 2/P | 7/P | 4/P | 4/P | 4/P | 6/P | 9/B | 2/B | 4/P |
| 4 | 6/B | 5/B | 8/B | 8/P | 8/P | 3/P | 2/P | 9/P | 1/P | 8/P | 3/P | 1/P | 3/P | 2/P | 1/P | 1/P |
| 5 | 6/P | 2/Y | 8/Y | 4/Y | 3/Y | 7/Y | 5/P | 6/P | 4/P | 1/Y | 9/P | 1/P | 3/P | 3/P | 8/P | 3/Y |
| 6 | 7/P | 6/P | 4/Y | 8/Y | 3/Y | 1/Y | 8/P | 9/P | 5/P | 1/P | 1/Y | 1/P | 6/P | 8/P | 9/Y | 2/Y |
| 7 | 5/P | 9/P | 2/Y | 8/Y | 2/B | 2/Y | 1/P | 2/P | 7/P | 1/P | 5/P | 1/Y | 4/P | 8/P | 8/P | 8/P |
| 8 | 4/P | 1/P | 9/B | 2/P | 5/B | 8/P | 1/P | 9/P | 4/P | 8/P | 1/P | 8/P | 4/P | 7/P | 3/P | 1/P |
| 9 | 7/B | 9/B | 4/P | 4/P | 2/B | 3/B | 8/B | 4/P | 6/P | 2/P | 7/P | 6/P | 2/P | 5/P | 2/P | 7/Y |
| 10 | 5/B | 8/B | 3/P | 9/P | 5/B | 6/P | 4/B | 7/P | 1/P | 9/P | 9/B | 6/P | 3/P | 2/P | 1/P | 9/P |
| 11 | 2/P | 5/P | 2/P | 7/P | 8/P | 9/P | 6/Y | 6/Y | 5/B | 6/B | 6/B | 3/P | 3/P | 8/P | 7/P | 7/P |
| 12 | 4/P | 6/P | 7/P | 1/P | 8/P | 3/P | 8/P | 9/P | 6/P | 2/P | 2/B | 9/P | 6/P | 9/P | 1/Y | 5/Y |
| 13 | 4/P | 9/B | 3/P | 4/Y | 1/P | 2/P | 5/Y | 4/Y | 6/P | 1/P | 6/P | 7/P | 4/P | 2/P | 5/P | 2/P |
| 14 | 9/P | 5/P | 1/P | 3/P | 5/P | 7/P | 5/Y | 2/Y | 1/P | 1/P | 1/P | 5/P | 4/P | 1/P | 4/P | 1/P |
| 15 | 6/P | 8/P | 6/B | 5/P | 2/P | 1/P | 2/P | 5/P | 1/P | 2/P | 3/P | 1/P | 9/B | 9/P | 1/B | 5/P |
| 16 | 7/P | 6/P | 3/Y | 4/Y | 9/P | 8/P | 5/P | 1/P | 5/Y | 8/Y | 3/Y | 3/P | 5/B | 7/P | 9/P | 3/Y |
| 17 | 7/P | 9/P | 4/Y | 8/Y | 2/P | 4/P | 6/B | 3/P | 3/Y | 4/Y | 7/Y | 8/P | 8/B | 8/B | 8/B | 2/P |
| 18 | 9/P | 7/P | 4/P | 7/Y | 8/P | 7/P | 4/P | 7/P | 4/P | 2/P | 7/B | 2/B | 7/B | 5/B | 2/B | 4/B |
| 19 | 7/P | 5/B | 4/P | 2/Y | 4/P | 6/P | 8/P | 9/P | 6/P | 4/P | 1/P | 5/P | 1/P | 5/P | 9/P | 8/P |
| 20 | 5/P | 5/B | 4/P | 2/P | 7/P | 1/P | 2/P | 5/P | 2/P | 8/P | 3/P | 1/P | 2/P | 4/P | 8/P | 8/P |

### R–AF 列

| 行号 | R | S | T | U | V | W | X | Y | Z | AA | AB | AC | AD | AE | AF |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| 2 | 3/P | 2/P | 2/P | 8/P | 7/P | 2/P | 4/P | 9/P | 7/P | 8/P | 6/B | 7/P | 5/P | 2/Y | 8/P |
| 3 | 1/P | 3/P | 6/B | 1/P | 8/P | 4/P | 9/B | 9/P | 2/P | 5/P | 1/P | 3/P | 2/P | 8/P | 7/Y |
| 4 | 3/P | 1/P | 6/P | 4/P | 9/P | 9/P | 9/P | 8/P | 9/P | 1/P | 2/P | 8/B | 2/Y | 3/P | 2/P |
| 5 | 8/P | 9/P | 9/P | 2/B | 2/B | 8/P | 4/B | 5/P | 4/B | 2/P | 2/P | 1/P | 6/P | 3/P | 5/P |
| 6 | 1/P | 2/P | 7/P | 4/P | 2/P | 1/P | 3/P | 5/P | 5/Y | 8/Y | 5/P | 3/P | 4/P | 7/P | 8/Y |
| 7 | 6/P | 9/P | 1/B | 8/P | 9/Y | 5/Y | 2/P | 5/P | 1/Y | 7/Y | 6/P | 9/P | 9/Y | 5/P | 3/Y |
| 8 | 4/P | 6/P | 5/P | 7/P | 3/Y | 4/Y | 6/P | 7/P | 9/P | 3/P | 2/P | 8/B | 1/B | 2/P | 9/Y |
| 9 | 8/P | 7/Y | 8/P | 4/P | 8/P | 7/B | 5/P | 5/P | 2/P | 6/P | 1/P | 3/P | 9/P | 3/P | 2/P |
| 10 | 9/P | 5/P | 5/P | 1/B | 6/P | 8/P | 8/Y | 4/P | 3/P | 1/Y | 8/P | 7/P | 1/Y | 8/P | 8/P |
| 11 | 3/P | 5/Y | 7/P | 3/B | 7/P | 8/P | 4/B | 3/P | 3/P | 5/P | 8/P | 4/P | 3/Y | 9/P | 8/Y |
| 12 | 1/P | 6/Y | 7/P | 5/P | 5/B | 4/P | 9/P | 2/P | 2/P | 2/P | 5/P | 8/P | 9/P | 5/P | 2/Y |
| 13 | 1/P | 7/P | 7/P | 6/P | 8/B | 5/Y | 6/Y | 8/P | 8/P | 1/P | 7/P | 4/Y | 3/B | 2/P | 6/P |
| 14 | 7/P | 3/P | 9/P | 6/P | 4/B | 1/Y | 3/Y | 9/Y | 7/P | 2/B | 9/P | 1/Y | 4/B | 9/P | 3/P |
| 15 | 8/P | 1/P | 7/P | 1/B | 7/B | 7/Y | 4/Y | 7/P | 1/P | 8/B | 2/P | 2/P | 2/P | 3/Y | 5/P |
| 16 | 4/Y | 8/Y | 7/P | 4/P | 8/P | 3/P | 8/P | 8/P | 7/P | 4/P | 9/P | 4/P | 1/P | 8/P | 5/P |
| 17 | 2/P | 8/P | 8/P | 1/P | 3/P | 7/P | 2/P | 5/P | 2/P | 6/P | 1/Y | 4/P | 1/P | 2/P | 6/P |
| 18 | 2/P | 3/P | 9/P | 1/P | 3/P | 7/P | 1/P | 1/B | 7/B | 9/Y | 3/P | 5/P | 6/P | 9/B | 2/P |
| 19 | 4/P | 3/P | 1/P | 2/B | 6/B | 2/B | 9/P | 6/P | 3/P | 7/P | 1/P | 6/P | 3/Y | 8/P | 7/P |
| 20 | 9/P | 6/P | 8/P | 2/P | 5/P | 3/P | 8/P | 5/P | 8/P | 8/P | 4/P | 1/P | 5/P | 1/P | 7/B |

### 数字频次核对

| 数字 | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| 出现次数 | 74 | 78 | 60 | 60 | 63 | 50 | 63 | 81 | 60 |

原题来源：`Excel_Athlete_Basics_Revisited.xlsx` 的 `Case` 与 `Map` 工作表。
