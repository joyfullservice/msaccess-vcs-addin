SELECT
  qryStrings.ID,
  qryStrings.msgid,
  qryStrings.Context,
  qryStrings.Comments,
  tblTranslation.Translation,
  qryStrings.LanguageID AS Lang,
  qryStrings.Reference,
  IIf((Len([msgid]) = 0), 1, 2) AS SortRank,
  [Context] & "|" & [msgid] AS [Key],
  GetSumOfCharacters([msgid]) + Len([msgid]) AS Weight
FROM
  qryStrings
  LEFT JOIN tblTranslation
    ON (
      (qryStrings.ID = tblTranslation.StringID)
      AND (qryStrings.LanguageID = tblTranslation.Language)
    )
ORDER BY
  IIf((Len([msgid]) = 0), 1, 2),
  [Context] & "|" & [msgid],
  GetSumOfCharacters([msgid]) + Len([msgid]);
