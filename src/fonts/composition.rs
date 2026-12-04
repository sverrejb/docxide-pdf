//! Canonical composition of a letter and one combining diacritical mark.

/// Whether `ch` is in the Combining Diacritical Marks block.
pub(crate) fn is_combining_mark(ch: char) -> bool {
    ('\u{300}'..='\u{36F}').contains(&ch)
}

/// The precomposed character Unicode's canonical composition (NFC) makes of
/// `base` followed by `mark`.
pub(crate) fn compose(base: char, mark: char) -> Option<char> {
    COMPOSITIONS
        .iter()
        .filter(|&&(m, _)| m == mark)
        .find_map(|(_, pairs)| {
            let mut chars = pairs.chars();
            while let (Some(b), Some(composed)) = (chars.next(), chars.next()) {
                if b == base {
                    return Some(composed);
                }
            }
            None
        })
}

/// Every primary composite whose canonical decomposition is one character and
/// one mark of U+0300..U+036F, by mark: base, composed, base, composed, ...
/// Generated from Python's `unicodedata` (Unicode 13); Unicode's
/// normalization stability policy keeps these compositions fixed.
const COMPOSITIONS: &[(char, &str)] = &[
    ('\u{300}', "AÀEÈIÌNǸOÒUÙWẀYỲaàeèiìnǹoòuùwẁyỳ"),
    ('\u{300}', "¨῭ÂẦÊỀÔỒÜǛâầêềôồüǜĂẰăằĒḔēḕŌṐōṑƠỜ"),
    ('\u{300}', "ơờƯỪưừΑᾺΕῈΗῊΙῚΟῸΥῪΩῺαὰεὲηὴιὶοὸυὺ"),
    ('\u{300}', "ωὼϊῒϋῢЕЀИЍеѐиѝἀἂἁἃἈἊἉἋἐἒἑἓἘἚἙἛἠἢ"),
    ('\u{300}', "ἡἣἨἪἩἫἰἲἱἳἸἺἹἻὀὂὁὃὈὊὉὋὐὒὑὓὙὛὠὢὡὣ"),
    ('\u{300}', "ὨὪὩὫ᾿῍῾῝"),
    ('\u{301}', "AÁCĆEÉGǴIÍKḰLĹMḾNŃOÓPṔRŔSŚUÚWẂYÝ"),
    ('\u{301}', "ZŹaácćeégǵiíkḱlĺmḿnńoópṕrŕsśuúwẃ"),
    ('\u{301}', "yýzź¨΅ÂẤÅǺÆǼÇḈÊẾÏḮÔỐÕṌØǾÜǗâấåǻæǽ"),
    ('\u{301}', "çḉêếïḯôốõṍøǿüǘĂẮăắĒḖēḗŌṒōṓŨṸũṹƠỚ"),
    ('\u{301}', "ơớƯỨưứΑΆΕΈΗΉΙΊΟΌΥΎΩΏαάεέηήιίοόυύ"),
    ('\u{301}', "ωώϊΐϋΰϒϓГЃКЌгѓкќἀἄἁἅἈἌἉἍἐἔἑἕἘἜἙἝ"),
    ('\u{301}', "ἠἤἡἥἨἬἩἭἰἴἱἵἸἼἹἽὀὄὁὅὈὌὉὍὐὔὑὕὙὝὠὤ"),
    ('\u{301}', "ὡὥὨὬὩὭ᾿῎῾῞"),
    ('\u{302}', "AÂCĈEÊGĜHĤIÎJĴOÔSŜUÛWŴYŶZẐaâcĉeê"),
    ('\u{302}', "gĝhĥiîjĵoôsŝuûwŵyŷzẑẠẬạậẸỆẹệỌỘọộ"),
    ('\u{303}', "AÃEẼIĨNÑOÕUŨVṼYỸaãeẽiĩnñoõuũvṽyỹ"),
    ('\u{303}', "ÂẪÊỄÔỖâẫêễôỗĂẴăẵƠỠơỡƯỮưữ"),
    ('\u{304}', "AĀEĒGḠIĪOŌUŪYȲaāeēgḡiīoōuūyȳÄǞÆǢ"),
    ('\u{304}', "ÕȬÖȪÜǕäǟæǣõȭöȫüǖǪǬǫǭȦǠȧǡȮȰȯȱΑᾹΙῙ"),
    ('\u{304}', "ΥῩαᾱιῑυῡИӢУӮиӣуӯḶḸḷḹṚṜṛṝ"),
    ('\u{306}', "AĂEĔGĞIĬOŎUŬaăeĕgğiĭoŏuŭȨḜȩḝΑᾸΙῘ"),
    ('\u{306}', "ΥῨαᾰιῐυῠАӐЕӖЖӁИЙУЎаӑеӗжӂийуўẠẶạặ"),
    ('\u{307}', "AȦBḂCĊDḊEĖFḞGĠHḢIİMṀNṄOȮPṖRṘSṠTṪ"),
    ('\u{307}', "WẆXẊYẎZŻaȧbḃcċdḋeėfḟgġhḣmṁnṅoȯpṗ"),
    ('\u{307}', "rṙsṡtṫwẇxẋyẏzżŚṤśṥŠṦšṧſẛṢṨṣṩ"),
    ('\u{308}', "AÄEËHḦIÏOÖUÜWẄXẌYŸaäeëhḧiïoötẗuü"),
    ('\u{308}', "wẅxẍyÿÕṎõṏŪṺūṻΙΪΥΫιϊυϋϒϔІЇАӒЕЁЖӜ"),
    ('\u{308}', "ЗӞИӤОӦУӰЧӴЫӸЭӬаӓеёжӝзӟиӥоӧуӱчӵыӹ"),
    ('\u{308}', "эӭіїӘӚәӛӨӪөӫ"),
    ('\u{309}', "AẢEẺIỈOỎUỦYỶaảeẻiỉoỏuủyỷÂẨÊỂÔỔâẩ"),
    ('\u{309}', "êểôổĂẲăẳƠỞơởƯỬưử"),
    ('\u{30A}', "AÅUŮaåuůwẘyẙ"),
    ('\u{30B}', "OŐUŰoőuűУӲуӳ"),
    ('\u{30C}', "AǍCČDĎEĚGǦHȞIǏKǨLĽNŇOǑRŘSŠTŤUǓZŽ"),
    ('\u{30C}', "aǎcčdďeěgǧhȟiǐjǰkǩlľnňoǒrřsštťuǔ"),
    ('\u{30C}', "zžÜǙüǚƷǮʒǯ"),
    ('\u{30F}', "AȀEȄIȈOȌRȐUȔaȁeȅiȉoȍrȑuȕѴѶѵѷ"),
    ('\u{311}', "AȂEȆIȊOȎRȒUȖaȃeȇiȋoȏrȓuȗ"),
    ('\u{313}', "ΑἈΕἘΗἨΙἸΟὈΩὨαἀεἐηἠιἰοὀρῤυὐωὠ"),
    ('\u{314}', "ΑἉΕἙΗἩΙἹΟὉΡῬΥὙΩὩαἁεἑηἡιἱοὁρῥυὑωὡ"),
    ('\u{31B}', "OƠUƯoơuư"),
    ('\u{323}', "AẠBḄDḌEẸHḤIỊKḲLḶMṂNṆOỌRṚSṢTṬUỤVṾ"),
    ('\u{323}', "WẈYỴZẒaạbḅdḍeẹhḥiịkḳlḷmṃnṇoọrṛsṣ"),
    ('\u{323}', "tṭuụvṿwẉyỵzẓƠỢơợƯỰưự"),
    ('\u{324}', "UṲuṳ"),
    ('\u{325}', "AḀaḁ"),
    ('\u{326}', "SȘTȚsștț"),
    ('\u{327}', "CÇDḐEȨGĢHḨKĶLĻNŅRŖSŞTŢcçdḑeȩgģhḩ"),
    ('\u{327}', "kķlļnņrŗsştţ"),
    ('\u{328}', "AĄEĘIĮOǪUŲaąeęiįoǫuų"),
    ('\u{32D}', "DḒEḘLḼNṊTṰUṶdḓeḙlḽnṋtṱuṷ"),
    ('\u{32E}', "HḪhḫ"),
    ('\u{330}', "EḚIḬUṴeḛiḭuṵ"),
    ('\u{331}', "BḆDḎKḴLḺNṈRṞTṮZẔbḇdḏhẖkḵlḻnṉrṟtṯ"),
    ('\u{331}', "zẕ"),
    ('\u{338}', "<≮=≠>≯←↚→↛↔↮⇐⇍⇒⇏⇔⇎∃∄∈∉∋∌∣∤∥∦∼≁≃≄"),
    ('\u{338}', "≅≇≈≉≍≭≡≢≤≰≥≱≲≴≳≵≶≸≷≹≺⊀≻⊁≼⋠≽⋡⊂⊄⊃⊅"),
    ('\u{338}', "⊆⊈⊇⊉⊑⋢⊒⋣⊢⊬⊨⊭⊩⊮⊫⊯⊲⋪⊳⋫⊴⋬⊵⋭"),
    ('\u{342}', "¨῁αᾶηῆιῖυῦωῶϊῗϋῧἀἆἁἇἈἎἉἏἠἦἡἧἨἮἩἯ"),
    ('\u{342}', "ἰἶἱἷἸἾἹἿὐὖὑὗὙὟὠὦὡὧὨὮὩὯ᾿῏῾῟"),
    ('\u{345}', "ΑᾼΗῌΩῼάᾴήῄαᾳηῃωῳώῴἀᾀἁᾁἂᾂἃᾃἄᾄἅᾅἆᾆ"),
    ('\u{345}', "ἇᾇἈᾈἉᾉἊᾊἋᾋἌᾌἍᾍἎᾎἏᾏἠᾐἡᾑἢᾒἣᾓἤᾔἥᾕἦᾖ"),
    ('\u{345}', "ἧᾗἨᾘἩᾙἪᾚἫᾛἬᾜἭᾝἮᾞἯᾟὠᾠὡᾡὢᾢὣᾣὤᾤὥᾥὦᾦ"),
    ('\u{345}', "ὧᾧὨᾨὩᾩὪᾪὫᾫὬᾬὭᾭὮᾮὯᾯὰᾲὴῂὼῲᾶᾷῆῇῶῷ"),
];

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn composes_letters_with_their_marks() {
        assert_eq!(compose('o', '\u{301}'), Some('\u{F3}'));
        assert_eq!(compose('e', '\u{302}'), Some('\u{EA}'));
        assert_eq!(compose('o', '\u{303}'), Some('\u{F5}'));
        assert_eq!(compose('c', '\u{327}'), Some('\u{E7}'));
        assert_eq!(compose('\u{415}', '\u{308}'), Some('\u{401}'));
        // No precomposed c with an acute below: it stays a separate mark.
        assert_eq!(compose('c', '\u{317}'), None);
        assert_eq!(compose('q', '\u{301}'), None);
        assert!(
            COMPOSITIONS
                .iter()
                .all(|(m, pairs)| is_combining_mark(*m) && pairs.chars().count() % 2 == 0)
        );
    }
}
