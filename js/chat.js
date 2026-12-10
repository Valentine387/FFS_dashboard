/* "Ask the data": a small rule-based assistant. It reads its keywords and follow-up questions from
   data/FFS_chatbot_keywords.xlsx (see the "Read me" sheet there), remembers the conversation and suggests follow-ups. */
(function () {
'use strict';
const X = window.FFS, $ = id => document.getElementById(id);
const FALLBACK = {"k":[["intent","how many; total; overview; summary; tell me about; combien; résumé; aperçu; cuántos; cuántas; resumen","summary","General figures: FFS running, people trained, women and men, projects, countries"],["intent","women; woman; female; females; men; male; gender; sex; girls; youth women; femmes; femme; hommes; genre; filles; mujeres; mujer; hombres; género; niñas","gender","Women and men trained"],["intent","trend; over time; per year; each year; by year; year by year; evolution; changed; change; growth; grow; increase; decrease; history; tendance; évolution; par année; augmentation; baisse; tendencia; evolución; por año; aumento; disminución","trend","Figures year by year"],["intent","where; which countries; which country; which provinces; which areas; top; largest; most; biggest; ranking; leading; highest; où; quels pays; quelles régions; classement; plus grand; dónde; qué países; principales; mayor","where","Ranking of countries (or provinces when one country is selected)"],["intent","type of activity; types of activity; activity; activities; kind of training; activité; activités; type d’activité; actividad; actividades; tipo de actividad","activity","Breakdown by type of activity"],["intent","sector; sectors; sector of production; secteur; secteurs; secteur de production; sectores; sector de producción","sector","Breakdown by sector of production"],["intent","donor; donors; funded; funding; funder; funders; financed; who paid; bailleur; bailleurs; financé; financement; donante; donantes; financiado; financiamiento","donor","Breakdown by donor"],["intent","project; projects; projet; projets; proyecto; proyectos","project","List of projects"],["intent","compare; comparison; versus; vs; compared; against; comparer; comparaison; par rapport; comparar; comparación; frente a","compare","Side-by-side comparison of two or more countries or regions"],["intent","report; make a report; create a report; write a report; rapport; faire un rapport; informe; reporte; hacer un informe","report","Prepares the report in the Reports tab"],["intent","help; what can you do; what can i ask; aide; que peux-tu faire; ayuda; qué puedes hacer","help","Explains what the assistant can do"],["intent","start over; new question; reset; clear; recommencer; nouvelle question; empezar de nuevo; nueva pregunta","reset","Forgets the conversation so far"],["intent","global; worldwide; all countries; everywhere; whole world; world; monde; mondial; tous les pays; partout; mundial; todos los países; en todo el mundo","all_places","Removes the country or region from the conversation"],["intent","all years; every year; whole period; toutes les années; toute la période; todos los años; todo el período","all_years","Removes the years from the conversation"],["activity","farmer business school; farmer business schools; business school; business schools; fbs; école d’entreprise agricole; écoles d’entreprise agricole; écoles d’entreprise; escuela de negocios; escuelas de negocios","FFS_Farmer Business Schools",""],["activity","classic farmer field school; livestock field school; livestock field schools; aquaculture field school; crop field school; crop-based field school; pastoral field school only","FFS_Farmer Field Schools (e.g. Livestock Field School, Aquaculture Field School, crop-based Field School)","“Farmer field school” on its own is not listed here because people use it for all activities. Add it if you want it to mean only this activity."],["activity","training of facilitators; facilitator; facilitators; tof; formation de facilitateurs; facilitateurs; fdf; capacitación de facilitadores; facilitadores","FFS_Training of Facilitators (ToF) (including refresher trainings)",""],["activity","training of master trainers; master trainer; master trainers; tomt; maîtres formateurs; formation de maîtres formateurs; formadores principales","FFS_Training of Master Trainers (ToMT) (including refresher trainings)",""],["activity","multi-sectoral; multisectoral; multi sectoral; agro-pastoral; agropastoral; agroforestry field school; farmer field and business school; multisectoriel; agro-pastoral; agroforesterie; multisectorial; agroforestal","FFS_Multi-sectoral Farmer Field Schools (e.g. agro-pastoral field school, agroforestry field school, farmer field and business school, etc.)",""],["activity","junior; jffls; junior farmer field and life school; life school; life schools; young people; youth; jeunes; écoles de vie; jóvenes; escuelas de vida","FFS_Junior Farmer Field and Life Schools",""],["activity","income generating; income-generating; iga; igas; input distribution; inputs; seeds and tools; activités génératrices de revenus; agr; intrants; generación de ingresos; insumos","Complementary FFS group-based activities (IGAs, input distribution, other)",""],["activity","credit; credits; finance; savings; vsla; savings group; loans; crédit; épargne; microfinance; crédito; ahorro; préstamos","Complementary FFS group-based activities (finance and credits)",""],["sector","agriculture; crop; crops; farming; cultures; agricole; agricultura; cultivos","Agriculture",""],["sector","livestock; animal; animals; cattle; goats; sheep; poultry; pastoral; pastoralists; élevage; bétail; ganadería; ganado","Livestock",""],["sector","fishery; fisheries; fish; fishing; aquaculture; pêche; poisson; pesca; acuicultura","Fishery",""],["sector","forestry; forest; forests; trees; forêt; foresterie; forestal; bosques","Forestry",""],["sector","land and water; water; irrigation; soil; soils; eau; sol; terres; agua; suelo; tierras","Land and Water",""],["sector","livelihoods; livelihood; cash; moyens d’existence; argent; medios de vida; efectivo","Livelihoods and cash",""],["sector","nutrition; health; santé; nutrición; salud","Nutrition and Human health",""],["region","africa; african; afrique; áfrica","Africa","FAO region"],["region","asia; asian; pacific; asia and the pacific; asie; pacifique; asie et pacifique; asia y el pacífico","Asia and the Pacific","FAO region"],["region","europe; central asia; europe and central asia; europe et asie centrale; europa; asia central; europa y asia central","Europe and Central Asia","FAO region"],["region","latin america; caribbean; latin america and the caribbean; amérique latine; caraïbes; américa latina; caribe","Latin America and the Caribbean","FAO region"],["region","near east; north africa; middle east; near east and north africa; mena; proche-orient; afrique du nord; moyen-orient; cercano oriente; norte de áfrica; oriente medio","Near East and North Africa","FAO region"],["subregion","central africa; afrique centrale; áfrica central","Central Africa","FAO sub-region (name without the code)"],["subregion","eastern africa; east africa; afrique de l’est; afrique orientale; áfrica oriental","Eastern Africa","FAO sub-region (name without the code)"],["subregion","southern africa; afrique australe; áfrica austral","Southern Africa","FAO sub-region (name without the code)"],["subregion","west africa; western africa; afrique de l’ouest; áfrica occidental","West Africa","FAO sub-region (name without the code)"],["subregion","pacific islands; îles du pacifique; islas del pacífico","Pacific Islands","FAO sub-region (name without the code)"],["subregion","mesoamerica; central america; amérique centrale; mesoamérica; centroamérica","Mesoamerica","FAO sub-region (name without the code)"],["subregion","south america; amérique du sud; américa del sur; sudamérica","South America","FAO sub-region (name without the code)"],["subregion","sahel","West Africa","FAO sub-region (name without the code)"],["country","drc; dr congo; congo kinshasa; rdc; rd congo","Democratic Republic of the Congo","Other name for a country in the database"],["country","tanzania; tanzanie","United Republic of Tanzania","Other name for a country in the database"],["country","ivory coast; cote d’ivoire; cote divoire","Côte d'Ivoire","Other name for a country in the database"],["country","syria; syrie; siria","Syrian Arab Republic","Other name for a country in the database"],["country","palestine; gaza; west bank; palestina","West Bank - Gaza Strip","Other name for a country in the database"],["country","laos; lao pdr","Lao People's Democratic Republic","Other name for a country in the database"],["country","vietnam","Viet Nam","Other name for a country in the database"],["country","moldova; moldavie","Republic of Moldova","Other name for a country in the database"],["country","iran","Iran (Islamic Republic of)","Other name for a country in the database"],["country","bolivia; bolivie","Bolivia (Plurinational State of)","Other name for a country in the database"],["country","venezuela","Venezuela (Bolivarian Republic of)","Other name for a country in the database"],["country","turkey; turquie; turquía; turkiye","Türkiye","Other name for a country in the database"],["country","centrafrique; république centrafricaine; rca","Central African Republic","Other name for a country in the database"],["country","east timor; timor","Timor-Leste","Other name for a country in the database"],["country","png","Papua New Guinea","Other name for a country in the database"],["country","the gambia","Gambia","Other name for a country in the database"],["country","kyrgyz","Kyrgyzstan","Other name for a country in the database"],["country","ethiopie; etiopía","Ethiopia","Other name for a country in the database"],["country","ouganda","Uganda","Other name for a country in the database"],["country","somalie","Somalia","Other name for a country in the database"],["country","soudan du sud; sudán del sur","South Sudan","Other name for a country in the database"],["country","soudan; sudán","Sudan","Other name for a country in the database"],["country","yémen","Yemen","Other name for a country in the database"],["country","egypte; égypte; egipto","Egypt","Other name for a country in the database"],["country","cameroun; camerún","Cameroon","Other name for a country in the database"],["country","niger","Niger","Other name for a country in the database"],["country","nigéria","Nigeria","Other name for a country in the database"],["country","kenia","Kenya","Other name for a country in the database"],["country","mozambique; moçambique","Mozambique","Other name for a country in the database"],["country","pakistán","Pakistan","Other name for a country in the database"],["donor","eu; european union; union européenne; ue; unión europea","European Union","Counts every donor whose name contains this text"],["donor","usa; usaid; united states; us government; états-unis; estados unidos","United States of America","Counts every donor whose name contains this text"],["donor","uk; united kingdom; fcdo; royaume-uni; reino unido","United Kingdom","Counts every donor whose name contains this text"],["donor","gef; global environment facility; fem","GEF","Counts every donor whose name contains this text"],["donor","gcf; green climate fund; fonds vert pour le climat","Green Climate Fund","Counts every donor whose name contains this text"],["donor","ifad; fida","IFAD","Counts every donor whose name contains this text"],["donor","world bank; banque mondiale; banco mundial","World Bank","Counts every donor whose name contains this text"],["donor","ocha; humanitarian pooled funds","OCHA","Counts every donor whose name contains this text"],["donor","un women; onu femmes; onu mujeres","UN Women","Counts every donor whose name contains this text"],["donor","undp; pnud","UNDP","Counts every donor whose name contains this text"],["donor","itc; international trade centre","International Trade Centre","Counts every donor whose name contains this text"],["donor","sweden; sida; suède; suecia","Swed","Counts every donor whose name contains this text"],["donor","norway; norvège; noruega","Norway","Counts every donor whose name contains this text"],["donor","switzerland; swiss; suisse; suiza","Switzerland","Counts every donor whose name contains this text"],["donor","canada; canadá","Canada","Counts every donor whose name contains this text"],["donor","japan; jica; japon; japón","Japan","Counts every donor whose name contains this text"],["donor","germany; allemagne; alemania","Germany","Counts every donor whose name contains this text"],["donor","flanders; flandre","Flanders","Counts every donor whose name contains this text"],["donor","sfera","SFERA","Counts every donor whose name contains this text"],["donor","pandemic fund; fonds de lutte contre les pandémies","Pandemic Fund","Counts every donor whose name contains this text"],["donor","peacebuilding fund; pbf","Peace","Counts every donor whose name contains this text"],["donor","gafsp","GAFSP","Counts every donor whose name contains this text"],["donor","fao regular programme; fao own funds","FAO","Counts every donor whose name contains this text"]],"f":[["start","none","summary","What are the global figures?","Quels sont les chiffres mondiaux ?","¿Cuáles son las cifras mundiales?"],["start","none","where","Which countries have the most FFS?","Quels pays ont le plus de champs-écoles ?","¿Qué países tienen más escuelas de campo?"],["start","none","gender","How many women were trained?","Combien de femmes ont été formées ?","¿Cuántas mujeres se capacitaron?"],["start","none","trend","How has this changed over the years?","Comment cela a-t-il évolué au fil des ans ?","¿Cómo ha cambiado con los años?"],["summary","any","gender","How many of them were women?","Combien de femmes parmi elles ?","¿Cuántas eran mujeres?"],["summary","any","trend","How has this changed over the years?","Comment cela a-t-il évolué au fil des ans ?","¿Cómo ha cambiado con los años?"],["summary","any","where","Where were most FFS running?","Où se trouvaient la plupart des champs-écoles ?","¿Dónde funcionaron la mayoría de las escuelas?"],["summary","any","activity","Which types of activity were used?","Quels types d’activité ont été utilisés ?","¿Qué tipos de actividad se usaron?"],["summary","any","donor","Who funded this work?","Qui a financé ce travail ?","¿Quién financió este trabajo?"],["summary","place","report","Make a report for {place}","Faire un rapport pour {place}","Hacer un informe para {place}"],["gender","any","trend","How has this changed over the years?","Comment cela a-t-il évolué au fil des ans ?","¿Cómo ha cambiado con los años?"],["gender","any","where","Where were most people trained?","Où la plupart des personnes ont-elles été formées ?","¿Dónde se capacitó a la mayoría?"],["gender","any","activity","Which types of activity trained them?","Quels types d’activité les ont formées ?","¿Qué tipos de actividad las capacitaron?"],["gender","country","region_of","What about the whole {region} region?","Et pour toute la région {region} ?","¿Y en toda la región {region}?"],["trend","any","where","Which countries drove this?","Quels pays expliquent cette évolution ?","¿Qué países impulsaron esto?"],["trend","any","gender","How many of them were women?","Combien de femmes parmi elles ?","¿Cuántas eran mujeres?"],["trend","any","activity","Which types of activity were used?","Quels types d’activité ont été utilisés ?","¿Qué tipos de actividad se usaron?"],["trend","place","report","Make a report for {place}","Faire un rapport pour {place}","Hacer un informe para {place}"],["where","top","focus_top","Tell me more about {top}","Dites-m’en plus sur {top}","Cuénteme más sobre {top}"],["where","top2","compare_top","Compare {top} with {second}","Comparer {top} et {second}","Comparar {top} con {second}"],["where","any","gender","How many of them were women?","Combien de femmes parmi elles ?","¿Cuántas eran mujeres?"],["where","any","trend","How has this changed over the years?","Comment cela a-t-il évolué au fil des ans ?","¿Cómo ha cambiado con los años?"],["activity","any","sector","And by sector of production?","Et par secteur de production ?","¿Y por sector de producción?"],["activity","any","gender","How many women were trained?","Combien de femmes ont été formées ?","¿Cuántas mujeres se capacitaron?"],["activity","any","where","Where were most FFS running?","Où se trouvaient la plupart des champs-écoles ?","¿Dónde funcionaron la mayoría de las escuelas?"],["sector","any","activity","Which types of activity were used?","Quels types d’activité ont été utilisés ?","¿Qué tipos de actividad se usaron?"],["sector","any","donor","Who funded this work?","Qui a financé ce travail ?","¿Quién financió este trabajo?"],["sector","any","trend","How has this changed over the years?","Comment cela a-t-il évolué au fil des ans ?","¿Cómo ha cambiado con los años?"],["donor","any","project","Which projects were funded?","Quels projets ont été financés ?","¿Qué proyectos se financiaron?"],["donor","any","where","Where were most FFS running?","Où se trouvaient la plupart des champs-écoles ?","¿Dónde funcionaron la mayoría de las escuelas?"],["donor","any","gender","How many women were trained?","Combien de femmes ont été formées ?","¿Cuántas mujeres se capacitaron?"],["project","any","donor","Who funded these projects?","Qui a financé ces projets ?","¿Quién financió estos proyectos?"],["project","place","report","Make a report for {place}","Faire un rapport pour {place}","Hacer un informe para {place}"],["compare","any","trend","How did they change over the years?","Comment ont-ils évolué au fil des ans ?","¿Cómo cambiaron con los años?"],["compare","any","gender","How many women were trained in each?","Combien de femmes formées dans chacun ?","¿Cuántas mujeres se capacitaron en cada uno?"],["compare","any","activity","Which types of activity did each use?","Quels types d’activité chacun a-t-il utilisés ?","¿Qué tipos de actividad usó cada uno?"],["any","country","region_of","What about the whole {region} region?","Et pour toute la région {region} ?","¿Y en toda la región {region}?"],["any","place","all_places","Show the global figures","Afficher les chiffres mondiaux","Mostrar las cifras mundiales"],["no_result","none","help","What can I ask?","Que puis-je demander ?","¿Qué puedo preguntar?"],["no_result","none","all_places","Show the global figures","Afficher les chiffres mondiaux","Mostrar las cifras mundiales"]]};   // used only if the keywords file cannot be read

const TXT = {
  en: {
    hello: 'Hello! Ask me about Farmer Field Schools: how many are running, how many people were trained, where, by whom and over which years. I will remember what we are talking about, so you can simply follow up.',
    all: 'all countries', you_asked: 'Looking at', period: 'Period',
    summary: '{place}, {period}: {ffs} FFS running and {tr} people trained{sex}. Projects: {proj} · Countries: {ctry}.', sex: ' ({fem} women and {male} men, so {pw} were women)',
    summary_tot: 'In addition, {n} facilitators and master trainers were trained to run future schools.',
    gender: '{place}, {period}: {fem} women and {male} men were trained, so women made up {pw} of the people trained.',
    gender_more: 'Women were the majority.', gender_less: 'Men were the majority.',
    gender_best: 'The share of women was highest in {y} ({p}).', gender_none: '{place}, {period}: no women or men are recorded among the people trained (the records only cover facilitators, master trainers or totals without a breakdown).',
    trend_up: 'FFS running went from {a} in {y0} to {b} in {y1} ({chg}).', trend_down: 'FFS running went from {a} in {y0} to {b} in {y1} ({chg}).',
    trend_peak: 'The busiest year was {y}, with {n} FFS running and {t} people trained.',
    trend_one: 'There is only one year in this selection, so there is no trend to show yet.',
    where: 'These are the {lvl} with the most FFS running, {place}, {period}:',
    where_lead: '{top} leads with {n} FFS running ({sh} of the total).',
    lvl_country: 'countries', lvl_area: 'provinces or regions',
    activity: 'People trained and FFS running by type of activity, {place}, {period}:',
    sector: 'People trained by sector of production, {place}, {period}:',
    donor: 'Donors ranked by people trained, {place}, {period}:',
    project: 'Projects ranked by FFS running, {place}, {period}:',
    compare: 'Here is how they compare, {period}:',
    compare_need: 'Which country or region should I compare {place} with?',
    compare_need0: 'Which countries or regions would you like to compare? For example, type “Kenya vs Uganda”.',
    dropped: 'There are no records for {was} here, so this answer covers all activities, sectors and donors.',
    report: 'I have prepared the report for {place}, {period}. It is shown below, and you can download it as PDF, Word or Excel.',
    help: 'You can ask about: how many FFS were running and how many people were trained; women and men; trends over the years; which countries or provinces lead; types of activity; sectors; donors and projects; and comparisons such as “Kenya vs Uganda”. Name a country, region, activity, sector, donor or years, and I will keep them for the next questions until you change them or say “start over”.',
    reset: 'Done, I have forgotten our conversation. What would you like to know?',
    nothing: 'I did not recognise a country, region, activity or topic in that. Here is what I can show you:',
    no_data: 'I found no records for {place}, {period}{extra}.',
    follow: 'You could also ask:', typing: 'Looking at the data…',
    col_ffs: 'FFS running', col_tr: 'People trained', col_fem: 'Women', col_male: 'Men', col_pw: '% women', col_year: 'Year', col_all: 'Individuals trained', col_proj: 'Project', col_donor: 'Donor',
    activity_w: 'activity', sector_w: 'sector', donor_w: 'donor', since: 'since', on: 'on'
  },
  fr: {
    hello: 'Bonjour ! Posez-moi des questions sur les champs-écoles : combien sont en cours, combien de personnes ont été formées, où, par qui et sur quelles années. Je garde le fil de la conversation, vous pouvez donc simplement poursuivre.',
    all: 'tous les pays', you_asked: 'Sélection', period: 'Période',
    summary: '{place}, {period} : {ffs} champs-écoles en cours et {tr} personnes formées{sex}. Projets : {proj} · Pays : {ctry}.', sex: ' ({fem} femmes et {male} hommes, soit {pw} de femmes)',
    summary_tot: 'En outre, {n} facilitateurs et maîtres formateurs ont été formés pour animer de futurs champs-écoles.',
    gender: '{place}, {period} : {fem} femmes et {male} hommes ont été formés ; les femmes représentent {pw} des personnes formées.',
    gender_more: 'Les femmes sont majoritaires.', gender_less: 'Les hommes sont majoritaires.',
    gender_best: 'La part des femmes a été la plus élevée en {y} ({p}).', gender_none: '{place}, {period} : aucune femme ni aucun homme n’est enregistré parmi les personnes formées (les données ne concernent que des facilitateurs, des maîtres formateurs ou des totaux sans ventilation).',
    trend_up: 'Les champs-écoles en cours sont passés de {a} en {y0} à {b} en {y1} ({chg}).', trend_down: 'Les champs-écoles en cours sont passés de {a} en {y0} à {b} en {y1} ({chg}).',
    trend_peak: 'L’année la plus active a été {y}, avec {n} champs-écoles en cours et {t} personnes formées.',
    trend_one: 'Cette sélection ne couvre qu’une année ; il n’y a donc pas encore de tendance.',
    where: 'Voici les {lvl} comptant le plus de champs-écoles en cours, {place}, {period} :',
    where_lead: '{top} arrive en tête avec {n} champs-écoles ({sh} du total).',
    lvl_country: 'pays', lvl_area: 'provinces ou régions',
    activity: 'Personnes formées et champs-écoles par type d’activité, {place}, {period} :',
    sector: 'Personnes formées par secteur de production, {place}, {period} :',
    donor: 'Bailleurs classés par personnes formées, {place}, {period} :',
    project: 'Projets classés par champs-écoles en cours, {place}, {period} :',
    compare: 'Voici la comparaison, {period} :',
    compare_need: 'Avec quel pays ou quelle région dois-je comparer {place} ?',
    compare_need0: 'Quels pays ou régions voulez-vous comparer ? Par exemple, tapez « Kenya vs Ouganda ».',
    dropped: 'Aucun enregistrement pour {was} ici ; cette réponse couvre donc toutes les activités, tous les secteurs et tous les bailleurs.',
    report: 'J’ai préparé le rapport pour {place}, {period}. Il s’affiche ci-dessous et peut être téléchargé en PDF, Word ou Excel.',
    help: 'Vous pouvez demander : le nombre de champs-écoles et de personnes formées ; les femmes et les hommes ; l’évolution dans le temps ; les pays ou provinces en tête ; les types d’activité ; les secteurs ; les bailleurs et projets ; et des comparaisons comme « Kenya vs Ouganda ». Indiquez un pays, une région, une activité, un secteur, un bailleur ou des années : je les garde pour les questions suivantes jusqu’à ce que vous les changiez ou disiez « recommencer ».',
    reset: 'C’est fait, j’ai oublié notre conversation. Que voulez-vous savoir ?',
    nothing: 'Je n’ai reconnu ni pays, ni région, ni activité, ni sujet. Voici ce que je peux vous montrer :',
    no_data: 'Aucun enregistrement trouvé pour {place}, {period}{extra}.',
    follow: 'Vous pouvez aussi demander :', typing: 'Recherche dans les données…',
    col_ffs: 'Champs-écoles', col_tr: 'Personnes formées', col_fem: 'Femmes', col_male: 'Hommes', col_pw: '% femmes', col_year: 'Année', col_all: 'Personnes formées', col_proj: 'Projet', col_donor: 'Bailleur',
    activity_w: 'activité', sector_w: 'secteur', donor_w: 'bailleur', since: 'depuis', on: 'sur'
  },
  es: {
    hello: '¡Hola! Pregúnteme sobre las escuelas de campo: cuántas están en curso, cuántas personas se capacitaron, dónde, con qué financiamiento y en qué años. Recuerdo de qué estamos hablando, así que puede simplemente seguir preguntando.',
    all: 'todos los países', you_asked: 'Selección', period: 'Período',
    summary: '{place}, {period}: {ffs} escuelas de campo en curso y {tr} personas capacitadas{sex}. Proyectos: {proj} · Países: {ctry}.', sex: ' ({fem} mujeres y {male} hombres; el {pw} fueron mujeres)',
    summary_tot: 'Además, se capacitó a {n} facilitadores y formadores principales para dirigir futuras escuelas.',
    gender: '{place}, {period}: se capacitó a {fem} mujeres y {male} hombres; las mujeres representan el {pw} de las personas capacitadas.',
    gender_more: 'Las mujeres fueron mayoría.', gender_less: 'Los hombres fueron mayoría.',
    gender_best: 'La proporción de mujeres fue más alta en {y} ({p}).', gender_none: '{place}, {period}: no hay mujeres ni hombres registrados entre las personas capacitadas (los registros solo incluyen facilitadores, formadores principales o totales sin desglose).',
    trend_up: 'Las escuelas en curso pasaron de {a} en {y0} a {b} en {y1} ({chg}).', trend_down: 'Las escuelas en curso pasaron de {a} en {y0} a {b} en {y1} ({chg}).',
    trend_peak: 'El año más activo fue {y}, con {n} escuelas en curso y {t} personas capacitadas.',
    trend_one: 'Esta selección cubre un solo año, así que aún no hay tendencia.',
    where: 'Estos son los {lvl} con más escuelas en curso, {place}, {period}:',
    where_lead: '{top} encabeza la lista con {n} escuelas ({sh} del total).',
    lvl_country: 'países', lvl_area: 'provincias o regiones',
    activity: 'Personas capacitadas y escuelas en curso por tipo de actividad, {place}, {period}:',
    sector: 'Personas capacitadas por sector de producción, {place}, {period}:',
    donor: 'Donantes según personas capacitadas, {place}, {period}:',
    project: 'Proyectos según escuelas en curso, {place}, {period}:',
    compare: 'Así se comparan, {period}:',
    compare_need: '¿Con qué país o región comparo {place}?',
    compare_need0: '¿Qué países o regiones quiere comparar? Por ejemplo, escriba «Kenya vs Uganda».',
    dropped: 'No hay registros para {was} aquí, así que esta respuesta abarca todas las actividades, sectores y donantes.',
    report: 'Preparé el informe para {place}, {period}. Aparece abajo y puede descargarlo en PDF, Word o Excel.',
    help: 'Puede preguntar: cuántas escuelas había y cuántas personas se capacitaron; mujeres y hombres; tendencias por año; qué países o provincias lideran; tipos de actividad; sectores; donantes y proyectos; y comparaciones como «Kenya vs Uganda». Indique un país, región, actividad, sector, donante o años y los mantendré en las siguientes preguntas hasta que los cambie o diga «empezar de nuevo».',
    reset: 'Listo, olvidé nuestra conversación. ¿Qué le gustaría saber?',
    nothing: 'No reconocí ningún país, región, actividad ni tema. Esto es lo que puedo mostrarle:',
    no_data: 'No encontré registros para {place}, {period}{extra}.',
    follow: 'También puede preguntar:', typing: 'Consultando los datos…',
    col_ffs: 'Escuelas en curso', col_tr: 'Personas capacitadas', col_fem: 'Mujeres', col_male: 'Hombres', col_pw: '% mujeres', col_year: 'Año', col_all: 'Personas capacitadas', col_proj: 'Proyecto', col_donor: 'Donante',
    activity_w: 'actividad', sector_w: 'sector', donor_w: 'donante', since: 'desde', on: 'sobre'
  }
};
const L = () => X.LANG;
const c = (k, v) => { let s = (TXT[L()] || TXT.en)[k] || TXT.en[k] || k; if (v) for (const x in v) s = s.split('{' + x + '}').join(v[x]); return s; };
const esc = X.esc, nf = X.nf, pf = X.pf, tv = X.tv;
const normT = s => ' ' + String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[’‘`]/g, "'").replace(/[^a-z0-9']+/g, ' ').replace(/\s+/g, ' ').trim() + ' ';

// ---------- keywords ----------
let KW = [], FU = [], READY = false;
function setKeywords(rows, follow) {
  KW = [];
  rows.forEach(([type, kws, means]) => {
    type = String(type || '').trim().toLowerCase(); means = String(means == null ? '' : means).trim(); if (!type || !means) return;
    String(kws || '').split(/[;\n]/).map(x => normT(x).trim()).filter(Boolean).forEach(k => KW.push({ type, k, means }));
  });
  // names that appear in the database are recognised without being listed
  const R = X.ROWS, add = (type, v, k) => { k = normT(k || v).trim(); if (k.length >= 3) KW.push({ type, k, means: v, auto: true }); };
  const ctry = X.uniq(R, 'ctry').filter(v => v !== 'Not specified' && !/office/i.test(v)), cset = new Set(ctry.map(v => normT(v).trim()));
  ctry.forEach(v => { add('country', v); const short = v.replace(/\s*\(.*\)\s*/g, ''); if (short !== v) add('country', v, short); });
  X.uniq(R, 'reg').filter(v => v !== 'Not specified').forEach(v => add('region', v));
  X.uniq(R, 'sub').filter(v => v !== 'Not specified').forEach(v => add('subregion', v.replace(/\s*\([A-Z]{3}\)$/, ''), v.replace(/\s*\([A-Z]{3}\)$/, '')));
  X.uniq(R, 'sec').filter(v => v !== 'Not specified').forEach(v => add('sector', v));
  X.uniq(R, 'donor').filter(v => v !== 'Not specified' && !/,/.test(v) && !cset.has(normT(v).trim())).forEach(v => add('donor', v));
  // translated sector and region names in the current language also work
  ['fr', 'es'].forEach(lg => { const d = (window.I18N_VALUES || {})[lg] || {}; Object.keys(d).forEach(en => { const tp = KW.find(x => x.auto && x.means === en && ['region', 'sector'].includes(x.type)); if (tp) add(tp.type, en, d[en]); }); });
  KW.sort((a, b) => b.k.length - a.k.length);
  FU = follow.map(r => ({ after: String(r[0] || '').trim(), needs: String(r[1] || 'any').trim(), action: String(r[2] || '').trim(), q: { en: r[3], fr: r[4] || r[3], es: r[5] || r[3] } })).filter(f => f.after && f.action && f.q.en);
}
async function loadKeywords() {
  try {
    const r = await fetch(X.CFG.CHAT_FILE || 'data/FFS_chatbot_keywords.xlsx', { cache: 'no-cache' }); if (!r.ok) throw new Error(r.status);
    const wb = XLSX.read(await r.arrayBuffer(), { type: 'array' });
    const rows = XLSX.utils.sheet_to_json(wb.Sheets.Keywords, { header: 1, defval: '' }).slice(1);
    const fol = XLSX.utils.sheet_to_json(wb.Sheets['Follow-ups'], { header: 1, defval: '' }).slice(1);
    if (!rows.length) throw new Error('empty');
    setKeywords(rows, fol);
  } catch (e) { console.warn('Keywords file not read, using the built-in list', e); setKeywords(FALLBACK.k, FALLBACK.f); }
  READY = true;
}

// ---------- understanding a message ----------
function parse(text) {
  let s = normT(text);
  const p = { places: [], acts: [], sec: [], donor: [], intents: [], y0: null, y1: null, any: false };
  const acts = X.uniq(X.ROWS, 'act');
  KW.forEach(w => {
    const k = ' ' + w.k + ' '; if (!s.includes(k)) return;
    s = s.split(k).join(' | ');
    const m = w.means;
    if (w.type === 'intent') { if (!p.intents.includes(m)) p.intents.push(m); }
    else if (w.type === 'country' || w.type === 'region' || w.type === 'subregion') { if (!p.places.some(x => x.t === w.type && x.v === m)) p.places.push({ t: w.type, v: m }); }
    else if (w.type === 'activity') { const hit = acts.filter(a => a === m || normT(a).includes(normT(m))); hit.forEach(a => { if (!p.acts.includes(a)) p.acts.push(a); }); }
    else if (w.type === 'sector') { if (!p.sec.includes(m)) p.sec.push(m); }
    else if (w.type === 'donor') { if (!p.donor.includes(m)) p.donor.push(m); }
    p.any = true;
  });
  const q = String(text);
  const yr = q.match(/\b(20\d\d)\s*(?:-|–|—|to|à|au|a|al|y|and|et|through|until|jusqu'?à|hasta)\s*(20\d\d)\b/i);
  if (yr) { p.y0 = Math.min(+yr[1], +yr[2]); p.y1 = Math.max(+yr[1], +yr[2]); }
  else { const all = (q.match(/\b20\d\d\b/g) || []).map(Number); if (all.length) { p.y0 = Math.min(...all); p.y1 = Math.max(...all); } }
  const now = new Date().getFullYear();
  if (!p.y0 && /last year|l'ann[ée]e derni[èe]re|el a[ñn]o pasado/i.test(q)) p.y0 = p.y1 = now - 1;
  if (!p.y0 && /this year|cette ann[ée]e|este a[ñn]o/i.test(q)) p.y0 = p.y1 = now;
  if (p.y0 && /since|depuis|desde/i.test(q) && p.y0 === p.y1) p.y1 = X.META.years[X.META.years.length - 1];
  if (p.y0) p.any = true;
  return p;
}

// ---------- conversation state ----------
let CTX = { places: [], acts: [], sec: [], donor: [], y0: null, y1: null, intent: null }, LAST = { top: [] }, PENDING = null;
const yearsOf = () => { const ys = X.selYears(); return CTX.y0 ? [CTX.y0, CTX.y1] : [ys[0], ys[ys.length - 1]]; };
const perOf = () => { const [a, b] = yearsOf(); return a === b ? String(a) : a + '–' + b; };
const placeOf = (places = CTX.places) => places.length ? places.map(x => tv(x.v)).join(', ') : c('all');
const inPlace = (r, pl) => pl.t === 'country' ? r.ctry === pl.v : pl.t === 'region' ? r.reg === pl.v : r.sub.replace(/\s*\([A-Z]{3}\)$/, '') === pl.v;
function rowsFor(places = CTX.places) {
  const [a, b] = yearsOf(), F = X.F;
  return X.ROWS.filter(r => (F.flag || !r.flag) && r.y >= a && r.y <= b && (!CTX.y0 && F.year.size ? F.year.has(r.y) : true) &&
    (!places.length || places.some(pl => inPlace(r, pl))) && (!CTX.acts.length || CTX.acts.includes(r.act)) && (!CTX.sec.length || CTX.sec.includes(r.sec)) &&
    (!CTX.donor.length || CTX.donor.some(d => r.donor.toLowerCase().includes(d.toLowerCase()))));
}
function ctxLine() {
  const bits = [c('you_asked') + ': ' + placeOf(), c('period') + ': ' + perOf()];
  if (CTX.acts.length) bits.push(c('activity_w') + ': ' + CTX.acts.map(tv).join(', '));
  if (CTX.sec.length) bits.push(c('sector_w') + ': ' + CTX.sec.map(tv).join(', '));
  if (CTX.donor.length) bits.push(c('donor_w') + ': ' + CTX.donor.join(', '));
  return `<div class="ctx">${esc(bits.join(' · '))}</div>`;
}

// ---------- answers ----------
const table = (head, rows) => `<table class="tbl"><thead><tr>${head.map((h, i) => `<th class="${i ? 'n' : ''}">${esc(h)}</th>`).join('')}</tr></thead><tbody>${rows.map(r => '<tr>' + r.map((v, i) => `<td class="${i ? 'n' : ''}">${esc(v)}</td>`).join('') + '</tr>').join('')}</tbody></table>`;
const bars = (items, fmt = nf) => { const max = Math.max(1, ...items.map(x => x[1])); return `<div class="bars">${items.map(([l, v]) => `<span>${esc(l)}</span><i style="width:${Math.max(2, 100 * v / max)}%"></i><b>${esc(fmt(v))}</b>`).join('')}</div>`; };
const pwOf = o => o.fem + o.male ? o.fem / (o.fem + o.male) : null;
function noData() { const extra = [CTX.acts.map(tv).join(', '), CTX.sec.map(tv).join(', '), CTX.donor.join(', ')].filter(Boolean).join(' · '); return `<p>${esc(c('no_data', { place: placeOf(), period: perOf(), extra: extra ? ' (' + extra + ')' : '' }))}</p>`; }
const A = {
  summary(rows) {
    const o = X.total(rows);
    let h = `<p>${esc(c('summary', { place: placeOf(), period: perOf(), ffs: nf(o.ffs), tr: nf(o.tr), sex: o.fem + o.male ? c('sex', { fem: nf(o.fem), male: nf(o.male), pw: pf(pwOf(o)) }) : '', proj: nf(o.proj.size), ctry: nf(o.ctry.size) }))}</p>`;
    if (o.tot) h += `<p>${esc(c('summary_tot', { n: nf(o.tot) }))}</p>`;
    return h;
  },
  gender(rows) {
    const o = X.total(rows), pw = pwOf(o); if (!(o.fem + o.male)) return `<p>${esc(c('gender_none', { place: placeOf(), period: perOf() }))}</p>`; let h = `<p>${esc(c('gender', { place: placeOf(), period: perOf(), fem: nf(o.fem), male: nf(o.male), pw: pf(pw) }))} ${esc(pw > .5 ? c('gender_more') : c('gender_less'))}</p>`;
    const gy = [...X.group(rows, r => r.y).entries()].sort((a, b) => a[0] - b[0]);
    if (gy.length > 1) { const best = gy.filter(e => e[1].fem + e[1].male > 0).sort((a, b) => pwOf(b[1]) - pwOf(a[1]))[0]; if (best) h += `<p>${esc(c('gender_best', { y: best[0], p: pf(pwOf(best[1])) }))}</p>`;
      h += table([c('col_year'), c('col_fem'), c('col_male'), c('col_pw')], gy.map(([y, g]) => [y, nf(g.fem), nf(g.male), pf(pwOf(g))])); }
    return h;
  },
  trend(rows) {
    const [a, b] = yearsOf(), gy = X.group(rows, r => r.y), ys = X.META.years.filter(y => y >= a && y <= b);
    if (ys.length < 2) return `<p>${esc(c('trend_one'))}</p>` + A.summary(rows);
    const f = y => gy.get(y) ? gy.get(y).ffs : 0, chg = f(ys[0]) ? (f(ys[ys.length - 1]) - f(ys[0])) / f(ys[0]) : null;
    let h = `<p>${esc(c(chg >= 0 ? 'trend_up' : 'trend_down', { a: nf(f(ys[0])), b: nf(f(ys[ys.length - 1])), y0: ys[0], y1: ys[ys.length - 1], chg: chg == null ? '–' : (chg >= 0 ? '+' : '') + pf(chg) }))} `;
    const pk = ys.slice().sort((x, y) => f(y) - f(x))[0]; if (pk && f(pk)) h += esc(c('trend_peak', { y: pk, n: nf(f(pk)), t: nf(gy.get(pk).tr) }));
    return h + '</p>' + table([c('col_year'), c('col_ffs'), c('col_tr'), c('col_fem'), c('col_male')], ys.map(y => { const g = gy.get(y) || X.total([]); return [y, nf(g.ffs), nf(g.tr), nf(g.fem), nf(g.male)]; }));
  },
  where(rows) {
    const one = CTX.places.length === 1 && CTX.places[0].t === 'country';
    const g = [...X.group(rows, one ? (r => r.a1 || null) : (r => r.ctry)).entries()].sort((a, b) => b[1].ffs - a[1].ffs || b[1].tr - a[1].tr).slice(0, 10);
    const tot = X.total(rows).ffs;
    LAST.top = one ? [] : g.map(e => ({ t: 'country', v: e[0] }));
    let h = `<p>${esc(c('where', { lvl: c(one ? 'lvl_area' : 'lvl_country'), place: placeOf(), period: perOf() }))}</p>`;
    h += table(['', c('col_ffs'), c('col_tr'), c('col_pw')], g.map(([k, o]) => [tv(k), nf(o.ffs), nf(o.tr), pf(pwOf(o))]));
    if (g.length && g[0][1].ffs && tot) h += `<p>${esc(c('where_lead', { top: tv(g[0][0]), n: nf(g[0][1].ffs), sh: pf(g[0][1].ffs / tot) }))}</p>`;
    return h;
  },
  activity(rows) {
    const g = [...X.group(rows, r => r.act).entries()].sort((a, b) => b[1].trAll - a[1].trAll);
    return `<p>${esc(c('activity', { place: placeOf(), period: perOf() }))}</p>` + table(['', c('col_all'), c('col_ffs')], g.map(([k, o]) => [tv(k), nf(o.trAll), nf(o.ffs)]));
  },
  sector(rows) {
    const g = [...X.group(rows, r => r.sec).entries()].sort((a, b) => b[1].tr - a[1].tr).filter(e => e[1].tr > 0);
    return `<p>${esc(c('sector', { place: placeOf(), period: perOf() }))}</p>` + bars(g.map(([k, o]) => [tv(k), o.tr]));
  },
  donor(rows) {
    const g = [...X.group(rows, r => r.donor).entries()].sort((a, b) => b[1].tr - a[1].tr).slice(0, 10);
    return `<p>${esc(c('donor', { place: placeOf(), period: perOf() }))}</p>` + table(['', c('col_tr'), c('col_ffs')], g.map(([k, o]) => [k, nf(o.tr), nf(o.ffs)]));
  },
  project(rows) {
    const info = {}; rows.forEach(r => { if (r.proj) info[r.proj] = [r.title, r.donor]; });
    const g = [...X.group(rows, r => r.proj || null).entries()].sort((a, b) => b[1].ffs - a[1].ffs || b[1].tr - a[1].tr).slice(0, 10);
    return `<p>${esc(c('project', { place: placeOf(), period: perOf() }))}</p>` + table([c('col_proj'), c('col_donor'), c('col_ffs'), c('col_tr')], g.map(([k, o]) => [k + ' – ' + String(info[k][0] || '').slice(0, 60), info[k][1], nf(o.ffs), nf(o.tr)]));
  },
  compare() {
    const pls = CTX.places;
    const cols = pls.map(pl => ({ pl, o: X.total(rowsFor([pl])) }));
    return `<p>${esc(c('compare', { period: perOf() }))}</p>` + table(['', ...cols.map(x => tv(x.pl.v))], [
      [c('col_ffs'), ...cols.map(x => nf(x.o.ffs))], [c('col_tr'), ...cols.map(x => nf(x.o.tr))], [c('col_fem'), ...cols.map(x => nf(x.o.fem))],
      [c('col_male'), ...cols.map(x => nf(x.o.male))], [c('col_pw'), ...cols.map(x => pf(pwOf(x.o)))], [X.t('m_proj'), ...cols.map(x => nf(x.o.proj.size))]]);
  }
};
function answer(intent) {
  if (intent === 'help') return { html: `<p>${esc(c('help'))}</p>`, after: 'start' };
  if (intent === 'compare') {
    if (CTX.places.length < 2) {
      PENDING = 'compare';
      if (!CTX.places.length) return { html: `<p>${esc(c('compare_need0'))}</p>`, chips: suggestPlaces() };
      return { html: `<p>${esc(c('compare_need', { place: placeOf() }))}</p>`, chips: suggestPlaces(CTX.places[0]) };
    }
    PENDING = null; return { html: A.compare() + ctxLine(), after: 'compare' };
  }
  let rows = rowsFor(), tt = X.total(rows), dropped = '';
  const empty = () => !rows.length || !(tt.ffs || tt.trAll);
  if (empty() && (CTX.acts.length || CTX.sec.length || CTX.donor.length)) {
    // nothing with the earlier activity / sector / donor: try again without them and say so
    const was = [CTX.acts.map(tv).join(', '), CTX.sec.map(tv).join(', '), CTX.donor.join(', ')].filter(Boolean).join(' · ');
    const keep = { acts: CTX.acts, sec: CTX.sec, donor: CTX.donor }; CTX.acts = []; CTX.sec = []; CTX.donor = [];
    rows = rowsFor(); tt = X.total(rows);
    if (empty()) Object.assign(CTX, keep); else dropped = `<p>${esc(c('dropped', { was }))}</p>`;
  }
  if (empty()) return { html: noData() + ctxLine(), after: 'no_result' };
  if (intent === 'report') {
    const pl = CTX.places.length === 1 ? CTX.places[0] : null, [a, b] = yearsOf();
    const scope = pl && pl.t === 'country' ? 'country' : pl && pl.t === 'region' ? 'region' : 'global';
    window.FFS_REPORT.prefill({ scope, which: pl ? pl.v : '', y0: a, y1: b, acts: CTX.acts });
    setTimeout(() => window.FFS_REPORT.preview(), 50);
    return { html: `<p>${esc(c('report', { place: placeOf(), period: perOf() }))}</p>`, after: 'summary' };
  }
  const fn = A[intent] || A.summary;
  return { html: dropped + fn(rows) + ctxLine(), after: A[intent] ? intent : 'summary' };
}
// places to offer when the person wants to compare
function suggestPlaces(base) {
  const rows = X.ROWS.filter(r => r.ctry !== 'Not specified' && !/office/i.test(r.ctry));
  let pool;
  if (base && base.t === 'country') { const reg = (rows.find(r => r.ctry === base.v) || {}).reg; pool = [...X.group(rows.filter(r => r.reg === reg && r.ctry !== base.v), r => r.ctry).entries()].sort((a, b) => b[1].ffs - a[1].ffs).slice(0, 4).map(e => ({ t: 'country', v: e[0] })); }
  else if (base && base.t === 'region') pool = X.uniq(rows, 'reg').filter(v => v !== base.v && v !== 'Not specified').slice(0, 4).map(v => ({ t: 'region', v }));
  else pool = [...X.group(rows, r => r.ctry).entries()].sort((a, b) => b[1].ffs - a[1].ffs).slice(0, 4).map(e => ({ t: 'country', v: e[0] }));
  return pool.map(pl => ({ label: tv(pl.v), run: () => { CTX.places = (base ? [base] : CTX.places).concat([pl]); return 'compare'; } }));
}
// follow-up questions from the "Follow-ups" sheet
function followUps(after, intent) {
  const one = CTX.places.length === 1 ? CTX.places[0] : null;
  const region = one && one.t === 'country' ? (X.ROWS.find(r => r.ctry === one.v) || {}).reg : null;
  const vals = { place: placeOf(), period: perOf(), top: LAST.top[0] ? tv(LAST.top[0].v) : '', second: LAST.top[1] ? tv(LAST.top[1].v) : '', region: region ? tv(region) : '' };
  const ok = f => (f.after === after || (f.after === 'any' && after !== 'start' && after !== 'no_result')) && f.action !== intent &&
    ({ any: true, none: true, place: !!CTX.places.length, country: !!(one && one.t === 'country' && region), top: LAST.top.length >= 1 && after === 'where', top2: LAST.top.length >= 2 && after === 'where' })[f.needs] !== false &&
    !(f.action === 'all_places' && !CTX.places.length);
  const out = [], seen = new Set();
  FU.filter(ok).forEach(f => { if (out.length >= 4 || seen.has(f.action)) return; let q = String(f.q[L()] || f.q.en); if (/\{(\w+)\}/.test(q) && [...q.matchAll(/\{(\w+)\}/g)].some(m => !vals[m[1]])) return;
    q = q.replace(/\{(\w+)\}/g, (_, k) => vals[k]); seen.add(f.action);
    out.push({ label: q, run: () => doAction(f.action, region) }); });
  return out;
}
function doAction(action, region) {
  if (action === 'focus_top' && LAST.top[0]) { CTX.places = [LAST.top[0]]; return 'summary'; }
  if (action === 'compare_top' && LAST.top[1]) { CTX.places = LAST.top.slice(0, 2); return 'compare'; }
  if (action === 'region_of' && region) { CTX.places = [{ t: 'region', v: region }]; return CTX.intent && CTX.intent !== 'report' ? CTX.intent : 'summary'; }
  if (action === 'all_places') { CTX.places = []; return CTX.intent && !['report', 'compare'].includes(CTX.intent) ? CTX.intent : 'summary'; }
  return action;
}

// ---------- the conversation on screen ----------
const ORDER = ['reset', 'help', 'compare', 'report', 'gender', 'trend', 'where', 'activity', 'sector', 'donor', 'project', 'summary'];
function say(who, html) { const d = document.createElement('div'); d.className = 'msg ' + who; d.innerHTML = html; $('chatLog').appendChild(d); $('chatLog').scrollTop = $('chatLog').scrollHeight; return d; }
function chips(list) {
  const box = $('chatChips');
  box.innerHTML = list.length ? `<span class="lbl">${esc(c('follow'))}</span>` : '';
  list.forEach(ch => { const b = document.createElement('button'); b.type = 'button'; b.textContent = ch.label; b.onclick = () => { say('me', esc(ch.label)); reply(ch.run()); }; box.appendChild(b); });
}
function reply(intent) {
  CTX.intent = intent === 'report' || intent === 'help' ? CTX.intent : intent;
  const r = answer(intent);
  say('bot', r.html);
  chips(r.chips || followUps(r.after || intent, intent));
  try { X.update && 0; } catch (e) {}
}
function ask(text) {
  text = String(text || '').trim(); if (!text) return;
  if (!READY) { setTimeout(() => ask(text), 200); return; }
  say('me', esc(text)); $('askQ').value = '';
  const p = parse(text);
  if (p.intents.includes('reset')) { CTX = { places: [], acts: [], sec: [], donor: [], y0: null, y1: null, intent: null }; PENDING = null; LAST.top = []; say('bot', `<p>${esc(c('reset'))}</p>`); chips(followUps('start')); return; }
  const compareMode = p.intents.includes('compare') || (PENDING === 'compare' && p.places.length);
  if (p.intents.includes('all_places')) CTX.places = [];
  // "which countries…" asks across countries, so a single country in the conversation is dropped
  if (p.intents.includes('where') && !p.places.length && /countries|pays|pa[ií]ses/i.test(text) && CTX.places.every(x => x.t === 'country')) CTX.places = [];
  if (p.places.length) CTX.places = compareMode ? [...CTX.places.filter(x => !p.places.some(y => y.v === x.v)), ...p.places].slice(-4) : p.places;
  if (compareMode && p.places.length >= 2) CTX.places = p.places;
  if (p.acts.length) CTX.acts = p.acts;
  if (p.sec.length) CTX.sec = p.sec;
  if (p.donor.length) CTX.donor = p.donor;
  if (p.intents.includes('all_years')) { CTX.y0 = CTX.y1 = null; }
  if (p.y0) { CTX.y0 = p.y0; CTX.y1 = p.y1; }
  // "funded by the EU" names a donor; it does not ask for the list of donors
  if (p.donor.length) p.intents = p.intents.filter(i => i !== 'donor');
  let intent = ORDER.find(i => p.intents.includes(i)) || (compareMode ? 'compare' : null);
  if (!intent) {
    if (!p.any) { say('bot', `<p>${esc(c('nothing'))}</p>`); chips(followUps('start')); return; }
    intent = CTX.intent && CTX.intent !== 'compare' ? CTX.intent : 'summary';   // a follow-up such as "and in 2024?" repeats the last kind of answer
  }
  if (intent !== 'compare') PENDING = null;
  reply(intent);
}
function start() { $('chatLog').innerHTML = ''; CTX = { places: [], acts: [], sec: [], donor: [], y0: null, y1: null, intent: null }; LAST.top = []; PENDING = null; say('bot', `<p>${esc(c('hello'))}</p>`); chips(followUps('start')); }
async function init() {
  $('askGo').onclick = () => ask($('askQ').value);
  $('askQ').addEventListener('keydown', e => { if (e.key === 'Enter') ask($('askQ').value); });
  $('chatNew').onclick = start;
  await loadKeywords(); start();
}
window.FFS_CHAT = { init, ask, lang() { if (READY) start(); }, get CTX() { return CTX; } };
})();
