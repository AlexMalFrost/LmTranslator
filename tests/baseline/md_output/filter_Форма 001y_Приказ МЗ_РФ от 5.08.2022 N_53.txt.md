---
filename: '[[filter_Форма 001y_Приказ МЗ_РФ от 5.08.2022 N_53]]'
entity: '[[EMERGENCY_EVENT]]'
folders:
- '[[EMERGENCY_EVENT]]'
- '[[АММБ]]'
- '[[Журнал учета приема пациентов и отказов в оказании медицинской помощи в стационарных условиях (по Приказу МЗ РФ от 5.08.2022 N_530н)]]'
file_type: txt
converted: '2026-12-23'
title: 'Фильтр: Форма 001y Приказ МЗ РФ от 5.08.2022 N 53'
description: Глобальный фильтр отчёта «Форма 001y Приказ МЗ РФ от 5.08.2022 N 53»
keywords:
- Форма
- 001y
- Приказ
- '2022'
- EMERGENCY_EVENT
parameters:
- Минуты даты с
- Час даты с
- Дата поступления с
- Минуты даты по
- Час даты по
- Дата поступления по
- Тип госпитализации (если нужно)
- Филиал (если нужно)
- Отделение госпитализации (если нужно)
- Вид травмы (если нужно)
- CURRENT_LPU_MAIN
---

{AmbulanceCard / CardLpu} = param(CURRENT_LPU_MAIN) And DateAdd("Minute", uqo("Минуты даты с",Const,"Int32") { ORDER, 2 } { Default_Value, 0 }, DateAdd("Hour", uqo("Час даты с",Const,"Int32") { ORDER, 1 } { Default_Value, 0 }, uqo("Дата поступления с",Const,"DateTime") { ORDER, 0 })) <= DateAdd("Minute", DatePart("Minute", {DeliveryDate}), DateAdd("Hour", DatePart("Hour", {DeliveryDate}), {EventDate})) And DateAdd("Minute", uqo("Минуты даты по",Const,"Int32") { ORDER, 5 } { Default_Value, 59 }, DateAdd("Hour", uqo("Час даты по",Const,"Int32") { ORDER, 4 } { Default_Value, 23 }, uqo("Дата поступления по",Const,"DateTime") { ORDER, 3 })) >= DateAdd("Minute", DatePart("Minute", {DeliveryDate}), DateAdd("Hour", DatePart("Hour", {DeliveryDate}), {EventDate})) And ({ChannelsHospitalisation / HospitalisationType} = uqo("Тип госпитализации (если нужно)",Choice,"AKUZ.CHANNELS_HOSPITALISATION","HospitalisationType") Or uqo("Тип госпитализации (если нужно)",Choice,"AKUZ.CHANNELS_HOSPITALISATION","HospitalisationType") { IsEmpty, True }) And ({MedicalcardRegistration / Division / Branch} = uqo("Филиал (если нужно)",Entity,"AKUZ.BRANCH") Or {TakeOverHospitalisation / Post / Division / Branch} = uqo("Филиал (если нужно)",Entity,"AKUZ.BRANCH") Or uqo("Филиал (если нужно)",Entity,"AKUZ.BRANCH") { IsEmpty, True }) And ({MedicalcardRegistration / Division} IN (uqo("Отделение госпитализации (если нужно)",Entity,"AKUZ.DIVISION")) Or uqo("Отделение госпитализации (если нужно)",Entity,"AKUZ.DIVISION") { IsEmpty, True }) And ({MedicalcardRegistration / TraumaType} IN (uqo("Вид травмы (если нужно)",Enum,"TraumaType")) Or uqo("Вид травмы (если нужно)",Enum,"TraumaType") { IsEmpty, True })