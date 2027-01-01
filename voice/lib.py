import sherpa_onnx as so,glob,numpy as np
D=glob.glob(__import__('os').environ.get('TTS','models')+'/st/*/')[0]
def tts(n=2):
    c=so.OfflineTtsConfig(model=so.OfflineTtsModelConfig(supertonic=so.OfflineTtsSupertonicModelConfig(duration_predictor=D+'duration_predictor.int8.onnx',text_encoder=D+'text_encoder.int8.onnx',vector_estimator=D+'vector_estimator.int8.onnx',vocoder=D+'vocoder.int8.onnx',tts_json=D+'tts.json',unicode_indexer=D+'unicode_indexer.bin',voice_style=D+'voice.bin'),num_threads=n))
    return so.OfflineTts(c)
def say(t,text,sid,lang,speed=1.0,steps=8):
    g=so.GenerationConfig(); g.sid=sid; g.speed=speed; g.num_steps=steps; g.extra={'lang':lang}
    a=t.generate(text,g); return np.array(a.samples,dtype=np.float32),a.sample_rate
def asr(lang): return so.OfflineRecognizer.from_sense_voice(model=D+'../../asr/model.int8.onnx',tokens=D+'../../asr/tokens.txt',num_threads=2,language=lang,use_itn=True)
def hear(r,a,sr):
    s=r.create_stream(); s.accept_waveform(sr,a); r.decode_stream(s); return s.result.text
