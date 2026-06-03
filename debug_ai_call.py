import requests, json

payload = {
    'topics': [{'title':'Test','content':['Example content'],'images':[],'subtopics':[]}],
    'instruction':'Create concise study notes with headings and key points.','provider':'auto'
}
try:
    r = requests.post('http://127.0.0.1:5000/ai_edit_notes', json=payload, timeout=120)
    print('STATUS', r.status_code)
    print(r.text)
except Exception as e:
    print('ERROR', e)
