from autocorrect import Speller
corr=Speller(lang='es')
def correct(text):
    return corr(text)
text="NO POR QUE PARA EL REPRESENTANTE LEGAL NO ES IMPORTANTE"
text=text.lower()
print(correct(text))

import spacy

nlp = spacy.load("es_core_news_md")  
text = "NO POR QUE PARA EL REPRESENTANTE LEGAL NO ES IMPORTANTE"
doc = nlp(text)  
lemmatized_text = " ".join([token.lemma_ for token in doc if not (token.is_punct or token.is_currency or token.is_bracket)])
print(lemmatized_text)  

def lematice(text):
    doc = nlp(text)
    lemmatized_text = " ".join([token.lemma_ for token in doc if not (token.is_punct or token.is_currency or token.is_bracket)])
    return lemmatized_text