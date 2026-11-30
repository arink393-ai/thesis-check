/* 內建學術常用語（降低排序權重用，不影響相似比例的計算）。 */
(function (root) {
  'use strict';
  const TCC = root.TCC = root.TCC || {};

  const ZH = [
    // 研究目的與架構
    '本研究旨在探討', '本研究之目的在於', '本研究目的為', '本研究的目的', '研究目的如下', '研究問題如下', '根據上述研究目的',
    '根據研究目的', '本研究提出以下研究問題', '研究背景與動機', '研究目的與問題', '名詞釋義', '研究範圍與限制', '研究限制',
    '本章將說明', '本章共分為', '以下分別說明', '茲分述如下', '分述如下', '如下所述', '綜合上述', '綜上所述', '由此可知', '換言之',
    '值得注意的是', '另一方面', '整體而言', '總而言之', '基於上述', '綜合以上', '近年來', '隨著科技的發展',
    // 結果陳述
    '研究結果顯示', '研究結果發現', '研究結果指出', '結果顯示', '研究發現', '本研究發現', '分析結果顯示', '統計結果顯示',
    '達顯著水準', '達到顯著水準', '未達顯著水準', '具有顯著差異', '有顯著差異', '無顯著差異', '顯著正相關', '顯著負相關',
    '呈現正相關', '呈現負相關', '具有正向影響', '具有負向影響', '具有預測力', '解釋變異量',
    // 方法常見用語
    '問卷調查法', '本研究採用問卷調查法', '採用問卷調查法', '以問卷調查法', '立意取樣', '便利取樣', '分層隨機抽樣',
    '叢集抽樣', '隨機抽樣', '李克特五點量表', '李克特氏五點量表', '李克特式五點量表', '五點量表', '描述性統計',
    '描述統計', '獨立樣本t檢定', '相依樣本t檢定', '單因子變異數分析', '雙因子變異數分析', '皮爾森積差相關',
    '積差相關', '多元迴歸分析', '階層迴歸分析', '結構方程模式', '驗證性因素分析', '探索性因素分析', '項目分析',
    '信度分析', '效度分析', '內部一致性', '內部一致性信度', '專家效度', '內容效度', '建構效度', '半結構式訪談',
    '深度訪談', '質性研究', '量化研究', '混合研究法', '準實驗研究', '準實驗設計', '實驗組與控制組', '前測與後測',
    '研究架構', '研究假設', '研究工具', '研究對象', '研究流程', '研究設計', '資料蒐集', '資料分析', '資料處理',
    '有效問卷', '問卷回收率', '有效回收率', '預試', '正式施測', '研究倫理', '知情同意', '研究參與者', '受試者',
    '文獻探討', '國內外相關研究', '相關文獻', '相關研究', '實務上的建議', '未來研究的建議', '對未來研究之建議',
  ];

  const EN = [
    'the purpose of this study is to', 'the purpose of this study was to', 'the purpose of the present study',
    'the aim of this study is to', 'the aim of this study was to', 'this study aims to', 'this study aimed to',
    'the present study', 'the current study', 'this study investigated', 'this study examined',
    'the following research questions', 'research questions were addressed', 'the research questions',
    'the results indicate that', 'the results indicated that', 'the results show that', 'the results showed that',
    'the results revealed that', 'the findings suggest that', 'the findings indicate that', 'the findings of this study',
    'findings revealed that', 'results of this study', 'in other words', 'on the other hand', 'in addition',
    'as a result', 'it is worth noting that', 'it should be noted that', 'to the best of our knowledge',
    'in recent years', 'taken together', 'in summary', 'in conclusion', 'with regard to', 'in terms of',
    'a questionnaire survey', 'a five point likert scale', 'five point likert scale', 'a likert scale', 'likert scale',
    'descriptive statistics', 'independent samples t test', 'paired samples t test', 'one way anova',
    'analysis of variance', 'pearson correlation', 'pearson product moment correlation', 'multiple regression analysis',
    'hierarchical regression analysis', 'structural equation modeling', 'confirmatory factor analysis',
    'exploratory factor analysis', "cronbach's alpha", 'internal consistency', 'semi structured interviews',
    'semi structured interview', 'thematic analysis', 'purposive sampling', 'convenience sampling', 'random sampling',
    'quasi experimental design', 'experimental group', 'control group', 'pretest and posttest', 'pre test and post test',
    'statistically significant', 'significant difference', 'no significant difference', 'significant differences',
    'data collection', 'data analysis', 'informed consent', 'limitations of the study', 'future research',
    'mixed methods', 'qualitative research', 'quantitative research', 'participants were', 'were randomly assigned',
    'research design', 'literature review', 'review of the literature', 'theoretical framework', 'conceptual framework',
    'pedagogical implications', 'suggestions for future research', 'were used to analyze the data',
    'was used to analyze the data', 'the data were analyzed', 'the internal consistency of the scale',
  ];

  // 帶變數的常見句型（以正規式比對原文）
  const PATTERNS = [
    /如[表圖]\s*[\d一二三四五六七八九十]+(?:[-－.]\d+)*\s*所示/g,
    /(?:見|參見|詳見)[表圖]\s*[\d一二三四五六七八九十]+(?:[-－.]\d+)*/g,
    /\b(?:as\s+shown\s+in|see)\s+(?:table|figure)\s+\d+(?:\.\d+)?/gi,
    /\b(?:table|figure)\s+\d+(?:\.\d+)?\s+(?:shows|presents|summarizes|illustrates)\b/gi,
    /[ptFrRχ]\s*[(（]?\s*\d*\s*[)）]?\s*[=<>＝＜＞]\s*[-−]?\d*\.\d+/g,
  ];

  TCC.phrases = { ZH, EN, PATTERNS };
  if (typeof module === 'object' && module.exports) module.exports = TCC.phrases;
})(typeof self !== 'undefined' ? self : globalThis);
