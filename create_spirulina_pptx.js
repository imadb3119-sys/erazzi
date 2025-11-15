const PptxGenJS = require('pptxgenjs');

// Create a new presentation
let pptx = new PptxGenJS();

// Define a color scheme for a cool design
const colors = {
    primary: '1E3A8A', // Dark blue
    secondary: '06B6D4', // Cyan
    accent: '10B981', // Emerald
    background: 'F0F9FF', // Light blue background
    text: '1F2937', // Dark gray
    title: '0F172A' // Very dark blue
};

// Title slide
let slide1 = pptx.addSlide();
slide1.background = { color: colors.background };
slide1.addText('Spirulina (Arthrospira)', {
    x: 1, y: 1.5, w: 8, h: 1,
    fontSize: 44,
    color: colors.title,
    bold: true,
    align: 'center'
});
slide1.addText('Un Super-Aliment pour l\'Humanité et les Animaux', {
    x: 1, y: 3, w: 8, h: 0.5,
    fontSize: 24,
    color: colors.secondary,
    align: 'center'
});

// Slide 2: Définition
let slide2 = pptx.addSlide();
slide2.background = { color: colors.background };
slide2.addText('1. C\'est quoi la Spiruline ?', {
    x: 0.5, y: 0.3, w: 9, h: 0.8,
    fontSize: 32,
    color: colors.primary,
    bold: true
});
slide2.addText('La spiruline est le nom vernaculaire de certaines cyanobactéries filamenteuses du genre Arthrospira. Ce sont des micro-organismes photosynthétiques procariontes à forme hélicoïdale. Par exemple, Arthrospira platensis et A. maxima sont les espèces les plus cultivées.', {
    x: 0.5, y: 1.2, w: 9, h: 2,
    fontSize: 18,
    color: colors.text,
    bullet: true
});
slide2.addText('Leur paroi est de type Gram négatif et elles contiennent de la chlorophylle et des phycobiliprotéines, ce qui leur confère un fort pouvoir photosynthétique.', {
    x: 0.5, y: 3.3, w: 9, h: 1,
    fontSize: 18,
    color: colors.text,
    bullet: true
});
slide2.addText('Ces algues bleues se développent naturellement dans des eaux chaudes (~35°C) riches en sels minéraux, avec un pH très élevé (8–11).', {
    x: 0.5, y: 4.5, w: 9, h: 0.8,
    fontSize: 18,
    color: colors.text,
    bullet: true
});

// Slide 3: Histoire et découverte
let slide3 = pptx.addSlide();
slide3.background = { color: colors.background };
slide3.addText('2. Histoire et Découverte', {
    x: 0.5, y: 0.3, w: 9, h: 0.8,
    fontSize: 32,
    color: colors.primary,
    bold: true
});
slide3.addText('La spiruline est connue depuis l\'Antiquité sur deux continents. Dans la Mésoamérique précolombienne, les Aztèques récoltaient une « algue bleue » sur le lac Texcoco qu\'ils appelaient tecuitlatl.', {
    x: 0.5, y: 1.2, w: 9, h: 1.5,
    fontSize: 18,
    color: colors.text,
    bullet: true
});
slide3.addText('La tribu kanembu du Tchad récolte encore aujourd\'hui le dihe, une pâte séchée de spiruline provenant des lacs locaux.', {
    x: 0.5, y: 2.8, w: 9, h: 1,
    fontSize: 18,
    color: colors.text,
    bullet: true
});
slide3.addText('Redécouverte au XXᵉ siècle : en 1940 par Pierre Dangeard, puis en 1964–1965 par Jean Leonard qui confirme que le dihe est constitué d\'Arthrospira.', {
    x: 0.5, y: 4, w: 9, h: 1.2,
    fontSize: 18,
    color: colors.text,
    bullet: true
});
slide3.addText('À partir des années 1970, promue par la FAO et la NASA comme « aliment du futur ».', {
    x: 0.5, y: 5.3, w: 9, h: 0.5,
    fontSize: 18,
    color: colors.text,
    bullet: true
});

// Slide 4: Valeur nutritionnelle
let slide4 = pptx.addSlide();
slide4.background = { color: colors.background };
slide4.addText('3. Valeur Nutritionnelle Détaillée', {
    x: 0.5, y: 0.3, w: 9, h: 0.8,
    fontSize: 32,
    color: colors.primary,
    bold: true
});
slide4.addText('• Protéines : 55–70% (profil complet d\'acides aminés essentiels)', {
    x: 0.5, y: 1.2, w: 4.5, h: 0.5,
    fontSize: 16,
    color: colors.accent,
    bullet: true
});
slide4.addText('• Glucides : 15–25% (polysaccharides bioactifs)', {
    x: 0.5, y: 1.8, w: 4.5, h: 0.5,
    fontSize: 16,
    color: colors.accent,
    bullet: true
});
slide4.addText('• Lipides : 5–7% (acide γ-linolénique, oméga-6)', {
    x: 0.5, y: 2.4, w: 4.5, h: 0.5,
    fontSize: 16,
    color: colors.accent,
    bullet: true
});
slide4.addText('• Minéraux : 7–12% (cendres)', {
    x: 0.5, y: 3, w: 4.5, h: 0.5,
    fontSize: 16,
    color: colors.accent,
    bullet: true
});
slide4.addText('• Vitamines : B1, B2, B6, B9, B12, A, E, K1', {
    x: 5, y: 1.2, w: 4.5, h: 0.5,
    fontSize: 16,
    color: colors.secondary,
    bullet: true
});
slide4.addText('• Pigments antioxydants : phycocyanine, chlorophylle, caroténoïdes', {
    x: 5, y: 1.8, w: 4.5, h: 0.5,
    fontSize: 16,
    color: colors.secondary,
    bullet: true
});
slide4.addText('• Qualifiée par la FAO comme « protéine hautement digestible » et par la NASA comme « aliment du futur »', {
    x: 0.5, y: 4, w: 9, h: 1,
    fontSize: 16,
    color: colors.text,
    bullet: true
});

// Slide 5: Comment la cultiver
let slide5 = pptx.addSlide();
slide5.background = { color: colors.background };
slide5.addText('3. Comment Cultiver la Spiruline', {
    x: 0.5, y: 0.3, w: 9, h: 0.8,
    fontSize: 32,
    color: colors.primary,
    bold: true
});
slide5.addText('• Bassins peu profonds (15–30 cm) circulaires ou en serpentin (raceways)', {
    x: 0.5, y: 1.2, w: 9, h: 0.5,
    fontSize: 18,
    color: colors.text,
    bullet: true
});
slide5.addText('• Eau douce chaude et alcaline : température 30–35°C, pH 9–10', {
    x: 0.5, y: 1.8, w: 9, h: 0.5,
    fontSize: 18,
    color: colors.text,
    bullet: true
});
slide5.addText('• Enrichissement en carbonates/bicarbonates de sodium, nitrates, phosphates, fer', {
    x: 0.5, y: 2.4, w: 9, h: 0.5,
    fontSize: 18,
    color: colors.text,
    bullet: true
});
slide5.addText('• Agitation de l\'eau (roue à palettes ou aération) pour maintenir la suspension', {
    x: 0.5, y: 3, w: 9, h: 0.5,
    fontSize: 18,
    color: colors.text,
    bullet: true
});
slide5.addText('• Récolte par filtration, concentration par centrifugation, séchage à basse température', {
    x: 0.5, y: 3.6, w: 9, h: 0.5,
    fontSize: 18,
    color: colors.text,
    bullet: true
});
slide5.addText('• Possible en mode artisanal (cendres de bois) ou industriel (photobioréacteurs)', {
    x: 0.5, y: 4.2, w: 9, h: 0.5,
    fontSize: 18,
    color: colors.text,
    bullet: true
});

// Slide 6: Régime alimentaire - Volaille
let slide6 = pptx.addSlide();
slide6.background = { color: colors.background };
slide6.addText('4. Spiruline en Alimentation Animale', {
    x: 0.5, y: 0.3, w: 9, h: 0.8,
    fontSize: 32,
    color: colors.primary,
    bold: true
});
slide6.addText('Volaille (Poulets de chair et Pondeuses)', {
    x: 0.5, y: 1, w: 9, h: 0.5,
    fontSize: 24,
    color: colors.secondary,
    bold: true
});
slide6.addText('• Doses : 0.3 à 5% de la ration (~3–50 g/kg d\'aliment)', {
    x: 0.5, y: 1.6, w: 9, h: 0.5,
    fontSize: 18,
    color: colors.text,
    bullet: true
});
slide6.addText('• Bénéfices : Augmentation du gain de poids, meilleure conversion alimentaire', {
    x: 0.5, y: 2.2, w: 9, h: 0.5,
    fontSize: 18,
    color: colors.text,
    bullet: true
});
slide6.addText('• En condition stressante (coccidiose) : Récupération plus rapide, digestibilité azotée élevée', {
    x: 0.5, y: 2.8, w: 9, h: 0.5,
    fontSize: 18,
    color: colors.text,
    bullet: true
});
slide6.addText('• Poules pondeuses : Plus d\'œufs, jaunes plus orange (caroténoïdes), cholestérol diminué', {
    x: 0.5, y: 3.4, w: 9, h: 0.5,
    fontSize: 18,
    color: colors.text,
    bullet: true
});

// Slide 7: Régime alimentaire - Ruminants
let slide7 = pptx.addSlide();
slide7.background = { color: colors.background };
slide7.addText('4. Spiruline en Alimentation Animale', {
    x: 0.5, y: 0.3, w: 9, h: 0.8,
    fontSize: 32,
    color: colors.primary,
    bold: true
});
slide7.addText('Ruminants (Vaches, Ovins, Caprins)', {
    x: 0.5, y: 1, w: 9, h: 0.5,
    fontSize: 24,
    color: colors.secondary,
    bold: true
});
slide7.addText('• Vaches laitières : Remplacement de 6% de tourteau de soja par 5% de spiruline', {
    x: 0.5, y: 1.6, w: 9, h: 0.5,
    fontSize: 18,
    color: colors.text,
    bullet: true
});
slide7.addText('• Résultats : Rendement laitier maintenu, augmentation du β-carotène et γ-linolénique', {
    x: 0.5, y: 2.2, w: 9, h: 0.5,
    fontSize: 18,
    color: colors.text,
    bullet: true
});
slide7.addText('• Agneaux : ~1–2 g de spiruline par 10 kg de poids corporel', {
    x: 0.5, y: 2.8, w: 9, h: 0.5,
    fontSize: 18,
    color: colors.text,
    bullet: true
});
slide7.addText('• Bénéfices : Hausse du poids vif final, ADG supérieur, bilan sanguin amélioré', {
    x: 0.5, y: 3.4, w: 9, h: 0.5,
    fontSize: 18,
    color: colors.text,
    bullet: true
});
slide7.addText('• Production de protéines microbiennes dans le rumen augmentée', {
    x: 0.5, y: 4, w: 9, h: 0.5,
    fontSize: 18,
    color: colors.text,
    bullet: true
});

// Slide 8: Comparaison avec autres compléments
let slide8 = pptx.addSlide();
slide8.background = { color: colors.background };
slide8.addText('4. Comparaison avec Autres Compléments', {
    x: 0.5, y: 0.3, w: 9, h: 0.8,
    fontSize: 32,
    color: colors.primary,
    bold: true
});
slide8.addText('• Profil nutritionnel unique : Acides aminés essentiels équivalents/supérieurs au soja', {
    x: 0.5, y: 1.2, w: 9, h: 0.5,
    fontSize: 18,
    color: colors.text,
    bullet: true
});
slide8.addText('• Lipides bénéfiques (γ-linolénique) et pigments antioxydants absents du soja', {
    x: 0.5, y: 1.8, w: 9, h: 0.5,
    fontSize: 18,
    color: colors.text,
    bullet: true
});
slide8.addText('• Protéine partiellement protégée de la dégradation ruminale (~20% échappe au rumen)', {
    x: 0.5, y: 2.4, w: 9, h: 0.5,
    fontSize: 18,
    color: colors.text,
    bullet: true
});
slide8.addText('• Peut remplacer partiellement le soja sans perte de rendement', {
    x: 0.5, y: 3, w: 9, h: 0.5,
    fontSize: 18,
    color: colors.text,
    bullet: true
});
slide8.addText('• Plus chère que le soja mais plus durable (efficace en eau et surface)', {
    x: 0.5, y: 3.6, w: 9, h: 0.5,
    fontSize: 18,
    color: colors.text,
    bullet: true
});

// Slide 9: Conclusion
let slide9 = pptx.addSlide();
slide9.background = { color: colors.background };
slide9.addText('5. Conclusion et Perspectives', {
    x: 0.5, y: 0.3, w: 9, h: 0.8,
    fontSize: 32,
    color: colors.primary,
    bold: true
});
slide9.addText('La spiruline s\'impose comme un complément alimentaire prometteur pour les animaux d\'élevage. Elle offre une richesse nutritionnelle exceptionnelle permettant de booster la croissance et la santé animale.', {
    x: 0.5, y: 1.2, w: 9, h: 1.2,
    fontSize: 18,
    color: colors.text,
    bullet: true
});
slide9.addText('Elle contribue à la durabilité des systèmes d\'élevage et pourrait réduire la dépendance aux importations de soja. La FAO la considère comme une « protéine hautement digestible ».', {
    x: 0.5, y: 2.5, w: 9, h: 1,
    fontSize: 18,
    color: colors.text,
    bullet: true
});
slide9.addText('Limitations : Coût élevé, risque de contamination, modification de l\'aspect des produits. Perspectives : Optimisation agronomique, intégration en agriculture biologique.', {
    x: 0.5, y: 3.6, w: 9, h: 1.2,
    fontSize: 18,
    color: colors.text,
    bullet: true
});
slide9.addText('Avec l\'essor des protéines alternatives, la spiruline pourrait devenir un complément standard de l\'alimentation animale.', {
    x: 0.5, y: 5, w: 9, h: 0.8,
    fontSize: 18,
    color: colors.text,
    bullet: true
});

// Save the presentation
pptx.writeFile({ fileName: 'spirulina.pptx' }).then(() => {
    console.log('PowerPoint created successfully!');
}).catch(err => {
    console.error('Error creating PowerPoint:', err);
});