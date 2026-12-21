/* ==============================================================================
   TCPI 指標計算邏輯: STK-02 
   指標定義: 急性缺血性中風發作 2 小時(含)內抵達急診，且在發作 3 小時(含)內接受靜脈血栓溶解劑(IV-tPA)治療
   撰寫重點: 展現跨表 JOIN、日期時間計算 (DATEDIFF)、以及複雜的臨床排除條件。
============================================================================== */

SELECT 
    Format([basic_info].[Admission_Date], "yyyy-mm") AS [年月],
    
    -- 計算分母 (Denominator): 符合黃金時間且無禁忌症之病患數
    COUNT(t_Denominator.H_ID) AS [符合適應症總人數_分母],
    
    -- 計算分子 (Numerator): 實際於3小時內施打 tPA 之病患數
    SUM(IIf(t_Numerator.H_ID IS NOT NULL, 1, 0)) AS [及時施打人數_分子],
    
    -- 計算達成率 (%)
    Round((SUM(IIf(t_Numerator.H_ID IS NOT NULL, 1, 0)) / COUNT(t_Denominator.H_ID)) * 100, 2) AS [STK-02_達成率]

FROM 
    (
        -- ==========================================
        -- 步驟 1: 建立分母母體 (符合適應症且無排除條件)
        -- ==========================================
        SELECT f.H_ID, f.Admission_Date
        FROM basic_info AS f
        INNER JOIN Final_Stroke_Diagnosis AS diag ON f.H_ID = diag.H_ID
        INNER JOIN timetable AS t ON f.H_ID = t.H_ID
        WHERE 
            -- 基本條件: 18歲以上，非院內中風，診斷為缺血性中風 (Type=1)
            f.age >= 18 
            AND f.Admission_sources <> 3 
            AND diag.Type_Stroke = 1
            
            -- 時間條件: 發作到抵達急診 (Onset-to-Door) <= 120 分鐘
            AND DATEDIFF("n", (t.[onset_Date] + t.[onset_time]), (t.[ER_OPD Date] + t.[ER_OPD time])) <= 120
            
            -- 排除條件: 排除在外院施打 tPA 者
            AND (t.[IV-tPA_location] <> '2' OR t.[IV-tPA_location] IS NULL)
            
            -- 排除條件: 排除有明確醫療或家屬拒絕等禁忌症者
            AND f.H_ID NOT IN (
                SELECT H_ID FROM Not_taking_IV_tPA 
                WHERE [no_TPA cause] IN ('2_1', '2_2', '2_3', '2_4', '2_5', '2_6', '2_7', '2_8', '2_9', '2_10', '2_11', '2_12', 
                                         '3_1', '3_2', '3_3', '3_4', '3_5', '3_6', '3_7', '3_8', '3_9', '3_10', '3_11', '3_12')
            )
    ) AS t_Denominator

    LEFT JOIN 
    (
        -- ==========================================
        -- 步驟 2: 建立分子條件 (成功於時間內處置者)
        -- ==========================================
        SELECT H_ID 
        FROM timetable
        WHERE 
            -- 處置條件: 發作到施打 tPA (Onset-to-Needle) <= 180 分鐘
            DATEDIFF("n", ([onset_Date] + [onset_time]), ([IV-tPA Date] + [IV-tPA time])) <= 180
            AND [IV-tPA_location] = '1'
    ) AS t_Numerator 
    ON t_Denominator.H_ID = t_Numerator.H_ID

GROUP BY 
    Format([basic_info].[Admission_Date], "yyyy-mm")
ORDER BY 
    Format([basic_info].[Admission_Date], "yyyy-mm") DESC;




