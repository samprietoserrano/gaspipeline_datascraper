SELECT
    eff_gas_day,
    Loc_Segment,
    IT,
    SUM(CASE WHEN Loc_QTI_Desc = 'Delivery points(s) quantity'             -- point rows
             THEN Operationally_Available_Capacity
             ELSE 0 END)  AS Total_Point_Op_Available_Capacity,
    SUM(CASE WHEN Loc_QTI_Desc = 'Segment(s) quantity'                     -- segment rows
             THEN Operationally_Available_Capacity
             ELSE 0 END)  AS Total_Segment_Op_Available_Capacity
FROM best_available_capacity.capacities
GROUP BY eff_gas_day, Loc_Segment, IT
ORDER BY eff_gas_day, Loc_Segment, IT;