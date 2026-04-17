pipeline {
  agent any

  environment {
    SOLUTION_FILE  = 'NewFrameWork\\NewFrameWork.sln'
    PROJECT_DIR    = 'NewFrameWork\\NewFrameWork'
    BUILD_CONFIG   = 'Debug'
    TEST_EXECUTABLE = 'NewFrameWork\\NewFrameWork\\bin\\Debug\\NewFrameWork.exe'
  }

  stages {
    stage('Checkout') {
      steps {
        checkout scm
      }
    }

    stage('Restore NuGet Packages') {
      steps {
        bat "nuget restore \"%SOLUTION_FILE%\""
      }
    }

    stage('Build Selenium Test Project') {
      steps {
        bat "MSBuild \"%SOLUTION_FILE%\" /p:Configuration=%BUILD_CONFIG% /p:Platform=\"Any CPU\" /t:Rebuild /m"
      }
    }

    stage('Run Selenium Tests') {
      steps {
        bat "\"%TEST_EXECUTABLE%\""
      }
    }
  }

  post {
    always {
      archiveArtifacts artifacts: 'NewFrameWork/NewFrameWork/bin/Debug/**/*', allowEmptyArchive: true
    }
    success {
      echo 'NewFrameWork Selenium tests executed successfully.'
    }
    failure {
      echo 'NewFrameWork Selenium tests failed.'
    }
  }
}
