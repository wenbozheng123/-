# 1. 基础镜像：用轻量的Python 3.9（适配你的项目，版本不要乱改）
FROM python:3.9-slim

# 2. 解决镜像内中文乱码问题（处理合同中文内容必备）
ENV LANG C.UTF-8

# 3. 设置容器内的工作目录（所有操作都在/app下）
WORKDIR /app

# 4. 复制宿主的依赖清单到容器内
COPY requirements.txt .

# 5. 安装依赖（--no-cache-dir减少镜像体积）
RUN pip install --no-cache-dir -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple

# 6. 复制宿主的所有项目文件（test.py等）到容器的/app目录
COPY . .

# 7. 在容器内创建「标准合同存储目录」（对应步骤2修改的BASE_DIR）
RUN mkdir -p /app/data

# 8. 容器启动时执行的命令（启动Flask服务）
CMD ["python", "main_test.py"]