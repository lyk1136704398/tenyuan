FROM 172.16.2.249:50000/lead-base/python:3.10-slim-bookworm

EXPOSE 8000

ENV HOST=0.0.0.0
ENV PORT=8000
ENV ROOT_PATH=

COPY . /root/
WORKDIR /root

RUN pip install -r ./requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple --trusted-host 172.16.2.249

CMD ["python", "run.py"]
