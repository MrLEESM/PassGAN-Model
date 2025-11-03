import subprocess  # PassGAN sample.py 호출
import os
import random
from collections import Counter, defaultdict
from msoffcrypto import OfficeFile 
import zipfile  
import openpyxl  
# - 방향 그래프 클래스 (인접 리스트 + 가중치)
# - 노드: 문자 (영어 a-zA-Z + 0-9, 62개)
# - 에지: (u, v, weight) 튜플 – u에서 v로의 전이 확률
# - 사이클 감지: DFS 재귀 + visited/rec_stack 
class DirectedGraph:
    def __init__(self):
        self.graph = defaultdict(list) 
        self.nodes = set() 

    def add_node(self, node):
        # 노드 추가: 그래프에 새 문자 노드 삽입
        if node not in self.nodes:
            self.nodes.add(node)

    def add_edge(self, u, v, weight=1.0):
        # 에지 추가: u -> v 방향 에지, weight=확률 (중복 피함)
        self.add_node(u)
        self.add_node(v)
        if (v, weight) not in self.graph[u]:
            self.graph[u].append((v, weight))

    def remove_edge(self, u, v):
        self.graph[u] = [(nei, w) for nei, w in self.graph[u] if nei != v]

    def has_cycle(self, node, visited, rec_stack):
        visited[node] = True
        rec_stack[node] = True
        for neighbor, _ in self.graph[node]:
            if not visited[neighbor]:
                if self.has_cycle(neighbor, visited, rec_stack):
                    return True
            elif rec_stack[neighbor]:  # 재귀 스택에 있으면 사이클
                return True
        rec_stack[node] = False  # 백트래킹
        return False

    def detect_cycle(self):
        # 전체 그래프 사이클 검사: 모든 노드 순회
        visited = {node: False for node in self.nodes}
        rec_stack = {node: False for node in self.nodes}
        for node in list(self.nodes):
            if not visited[node]:
                if self.has_cycle(node, visited, rec_stack):
                    return True, visited, rec_stack
        return False, visited, rec_stack

# 1. PassGAN으로 후보 생성 (RockYou 소규모 학습 후)
def generate_candidates(num_samples=50):
    # PassGAN sample.py 호출 (pretrained 체크포인트 가정)
    output_file = "gen_passwords.txt"
    subprocess.run([
        "python", "sample.py",  # PassGAN repo 내
        "--input-dir", "pretrained",
        "--checkpoint", "pretrained/checkpoints/50000.ckpt",  # Colab 학습 결과
        "--output", output_file,
        "--batch-size", "1024",
        "--num-samples", num_samples
    ])
    
    # 생성 파일 읽기 & 필터 (5-8자 알파벳/숫자)
    candidates = []
    if os.path.exists(output_file):
        with open(output_file, 'r') as f:
            for line in f:
                pw = line.strip()
                if 5 <= len(pw) <= 8 and pw.isalnum():
                    candidates.append(pw)
        os.remove(output_file)  
    return candidates[:num_samples]

# 2. 방향 그래프 빌드 + 사이클 감지/필터링
def build_and_filter_graph(candidates):
    G = DirectedGraph()
    charset = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789"
    for char in charset:
        G.add_node(char)  # 모든 가능한 문자 노드 초기화
    
    # 에지 빌드: PassGAN 후보에서 전이 쌍 추출 + 확률 계산
    transitions = Counter()
    for pw in candidates:
        for i in range(len(pw) - 1):
            transitions[(pw[i], pw[i+1])] += 1
    
    total_trans = sum(transitions.values())
    for (u, v), count in transitions.items():
        weight = count / total_trans if total_trans > 0 else 1.0
        G.add_edge(u, v, weight)  # 방향 에지 추가
    
    print(f"그래프: {len(G.nodes)} 노드, {sum(len(neis) for neis in G.graph.values())} 에지")
    
    # 사이클 감지
    has_cyc, visited, rec_stack = G.detect_cycle()
    removed = 0
    if has_cyc:
        # 사이클 에지 제거: rec_stack 기반 루프 에지 찾기 (반복 패턴 필터)
        for u in list(G.graph.keys()):
            for v, _ in G.graph[u][:]: 
                if rec_stack.get(v, False):
                    G.remove_edge(u, v)
                    removed += 1
    print(f"제거된 사이클 에지: {removed}")
    
    # 안전 후보 재생성: 가중치 우선 DFS 탐색 (5-8자)
    def dfs_weighted(start, length, path=[]):
        if len(path) == length:
            yield ''.join(path)
            return
        neighbors = G.graph.get(start, [])
        if neighbors:
            neighbors.sort(key=lambda x: x[1], reverse=True)
            for neighbor, _ in neighbors[:3]:  # 상위 3개 이웃만 (M1 부하 ↓)
                path.append(neighbor)
                yield from dfs_weighted(neighbor, length, path)
                path.pop()
    
    safe_candidates = []
    starts = random.sample(list(G.nodes), 10)  # 랜덤 시작 노드
    for start in starts:
        for length in range(5, 9):
            for pw in list(dfs_weighted(start, length))[:5]:
                if pw not in safe_candidates:
                    safe_candidates.append(pw)
                    if len(safe_candidates) >= 30:  # M1 RAM 최적 제한
                        break
            if len(safe_candidates) >= 30:
                break
    return safe_candidates

# 3. 파일 형식별 크랙 핸들러 (라이브러리 + 직접 시뮬)
def try_crack_file(file_path, password):
    ext = os.path.splitext(file_path)[1].lower()
    try:
        if ext == '.zip':
            with zipfile.ZipFile(file_path) as zf:
                zf.setpassword(password.encode())
                zf.testzip()  # 압축 테스트 (성공 시 None)
                print(f"ZIP 크랙 성공: {password}. 파일 목록: {zf.namelist()[:3]}...")
                return True
        elif ext in ['.xlsx', '.xls']:
            with OfficeFile(file_path) as of:
                of.load_key(password=password)
                wb = openpyxl.load_workbook(of, password=password)
                print(f"Excel 크랙 성공: {password}. 시트: {wb.sheetnames}")
                return True
        elif ext == '.docx':
            with OfficeFile(file_path) as of:
                of.load_key(password=password)
                print(f"Word 크랙 성공: {password}.")
                return True
        elif ext == '.pptx':
            with OfficeFile(file_path) as of:
                of.load_key(password=password)
                print(f"PowerPoint 크랙 성공: {password}.")
                return True
        elif ext == '.txt':
            with open(file_path, 'r') as f:  # TXT 시뮬
                content = f.read(100)
                print(f"TXT 크랙 성공: {password}. 미리보기: {content}...")
                return True
        else:
            print(f"지원 안 됨: {ext}")
            return False
    except Exception as e:
        return False  # 실패 시 다음 후보

# 4. 메인 크랙 실행
def crack_file_password(file_path):
    if not os.path.exists(file_path):
        print("파일 없음!")
        return None
    
    print(f"대상 파일: {file_path}")
    print("Generating candidates with PassGAN...")
    candidates = generate_candidates(50)
    print(f"Generated {len(candidates)} candidates.")
    
    print("Building graph and filtering cycles...")
    safe_candidates = build_and_filter_graph(candidates)
    print(f"Filtered to {len(safe_candidates)} safe candidates.")
    
    for pw in safe_candidates:
        if try_crack_file(file_path, pw):
            print(f"최종 크랙 성공: {pw}")
            return pw
    print("실패, 더 많은 후보 필요")
    return None

if __name__ == "__main__":
    file_path = input("파일 경로 입력 (e.g., /path/to/test.zip): ").strip()
    crack_file_password(file_path)