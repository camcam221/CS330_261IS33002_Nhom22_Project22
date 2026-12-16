FROM python:3.11-slim-bookworm

# Cài đặt Java (OpenJDK 17 cho Spark 3.5) và các tiện ích hệ thống
RUN apt-get update && apt-get install -y --no-install-recommends \
    default-jre-headless \
    curl \
    procps \
    ca-certificates \
    && rm -rf /var/lib/apt/lists/* \
    && if [ ! -d /usr/lib/jvm/default-java ]; then \
         ln -s "$(dirname "$(dirname "$(readlink -f "$(which java)")")")" /usr/lib/jvm/default-java; \
       fi

ENV JAVA_HOME=/usr/lib/jvm/default-java
ENV PYSPARK_PYTHON=python3
ENV PYSPARK_DRIVER_PYTHON=python3
ENV PYTHONPATH=/workspace

# Tải sẵn các file JAR Kafka Connector tương thích Spark 3.5.3 từ Google Maven Central mirror (tránh lỗi 403 của repo1.maven.org)
RUN mkdir -p /opt/spark-extra-jars && \
    curl -fsSL -o /opt/spark-extra-jars/spark-sql-kafka-0-10_2.12-3.5.3.jar \
      https://maven-central.storage-download.googleapis.com/maven2/org/apache/spark/spark-sql-kafka-0-10_2.12/3.5.3/spark-sql-kafka-0-10_2.12-3.5.3.jar && \
    curl -fsSL -o /opt/spark-extra-jars/spark-token-provider-kafka-0-10_2.12-3.5.3.jar \
      https://maven-central.storage-download.googleapis.com/maven2/org/apache/spark/spark-token-provider-kafka-0-10_2.12/3.5.3/spark-token-provider-kafka-0-10_2.12-3.5.3.jar && \
    curl -fsSL -o /opt/spark-extra-jars/kafka-clients-3.4.1.jar \
      https://maven-central.storage-download.googleapis.com/maven2/org/apache/kafka/kafka-clients/3.4.1/kafka-clients-3.4.1.jar && \
    curl -fsSL -o /opt/spark-extra-jars/commons-pool2-2.11.1.jar \
      https://maven-central.storage-download.googleapis.com/maven2/org/apache/commons/commons-pool2/2.11.1/commons-pool2-2.11.1.jar

WORKDIR /workspace

COPY requirements.txt /tmp/requirements.txt
RUN pip install --no-cache-dir -r /tmp/requirements.txt && rm -f /tmp/requirements.txt
