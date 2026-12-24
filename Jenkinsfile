pipeline {
    agent any

    environment {
        APP_PORT = '8000'
    }

    stages {
        stage('Checkout') {
            steps {
                checkout scm
            }
        }

        stage('Install Dependencies') {
            steps {
                script {
                    if (isUnix()) {
                        sh '''
                            python3 -m venv .venv
                            .venv/bin/pip install -r requirements.txt
                            .venv/bin/python create_excel.py
                        '''
                    } else {
                        bat '''
                            python -m venv .venv
                            .venv\\Scripts\\python.exe -m pip install -r requirements.txt
                            .venv\\Scripts\\python.exe create_excel.py
                        '''
                    }
                }
            }
        }

        stage('Deploy FastAPI App') {
            steps {
                script {
                    if (isUnix()) {
                        sh '''
                            pkill -f "uvicorn main:app" || true
                            JENKINS_NODE_COOKIE=dontKillMe nohup .venv/bin/uvicorn main:app --host 0.0.0.0 --port ${APP_PORT} > app.log 2>&1 &
                        '''
                    } else {
                        bat '''
                            powershell -Command "Start-Process -FilePath '%WORKSPACE%\\.venv\\Scripts\\uvicorn.exe' -ArgumentList 'main:app','--host','0.0.0.0','--port','%APP_PORT%' -WindowStyle Hidden"
                        '''
                    }
                }
            }
        }

        stage('Verify Health') {
            steps {
                script {
                    if (isUnix()) {
                        sh '''
                            sleep 3
                            .venv/bin/python -c "import urllib.request; print(urllib.request.urlopen('http://127.0.0.1:${APP_PORT}/health').read().decode())"
                        '''
                    } else {
                        bat '''
                            timeout /t 3 /nobreak > nul
                            .venv\\Scripts\\python.exe -c "import urllib.request; print(urllib.request.urlopen('http://127.0.0.1:%APP_PORT%/health').read().decode())"
                        '''
                    }
                }
            }
        }
    }
}
