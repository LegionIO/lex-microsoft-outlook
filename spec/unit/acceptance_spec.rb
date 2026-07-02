# frozen_string_literal: true

require 'spec_helper'

# ---------------------------------------------------------------------------
# Acceptance-criteria checklist spec
# Verifies structural / policy constraints that are hard to catch at runtime.
# ---------------------------------------------------------------------------

GEM_ROOT = File.expand_path('../..', __dir__)
LIB_DIR  = File.join(GEM_ROOT, 'lib')

RSpec.describe 'lex-outlook acceptance criteria' do
  # -------------------------------------------------------------------------
  # gemspec dependency assertions
  # -------------------------------------------------------------------------
  describe 'gemspec' do
    let(:spec) { Gem::Specification.load(File.join(GEM_ROOT, 'lex-outlook.gemspec')) }

    def runtime_deps
      spec.dependencies.select { |d| d.type == :runtime }.map(&:name)
    end

    it 'declares lex-identity-entra as a runtime dependency' do
      expect(runtime_deps).to include('lex-identity-entra')
    end

    it 'declares faraday as a runtime dependency' do
      expect(runtime_deps).to include('faraday')
    end

    it 'declares base64 as a runtime dependency' do
      expect(runtime_deps).to include('base64')
    end

    %w[legion-extensions legion-settings legion-logging legion-json legion-transport].each do |dep|
      it "declares #{dep} as a runtime dependency" do
        expect(runtime_deps).to include(dep)
      end
    end

    it 'does NOT declare lex-microsoft_teams as a dependency' do
      expect(runtime_deps).not_to include('lex-microsoft_teams')
    end

    it 'does NOT declare snappy as a dependency' do
      expect(spec.dependencies.map(&:name)).not_to include('snappy')
    end

    it 'does NOT declare legion-cache as a runtime dependency (Phase 2 only)' do
      expect(runtime_deps).not_to include('legion-cache')
    end
  end

  # -------------------------------------------------------------------------
  # Log-redaction policy — no PII in log calls across the entire gem
  # -------------------------------------------------------------------------
  describe 'log redaction policy' do
    let(:ruby_files) do
      Dir.glob(File.join(LIB_DIR, '**', '*.rb'))
    end

    FORBIDDEN_LOG_PATTERN = /
      log\s*[.(].*?\b(body|bodyPreview|subject|content|recipient)\b
    /xi.freeze

    it 'has no body/bodyPreview/subject/content/recipient interpolated in any log call' do
      violations = []
      ruby_files.each do |file|
        File.readlines(file).each_with_index do |line, idx|
          violations << "#{file}:#{idx + 1}: #{line.chomp}" if line.match?(FORBIDDEN_LOG_PATTERN)
        end
      end
      expect(violations).to be_empty,
        "Log redaction violations found:\n#{violations.join("\n")}"
    end
  end

  # -------------------------------------------------------------------------
  # Extension registration guard
  # -------------------------------------------------------------------------
  describe 'extension entry (outlook.rb)' do
    let(:source) do
      File.read(File.join(LIB_DIR, 'legion', 'extensions', 'outlook.rb'))
    end

    it 'guards extend Legion::Extensions::Core with const_defined?' do
      expect(source).to match(
        /Legion::Extensions\.const_defined\?\(:Core,\s*false\)/
      )
    end

    it 'does not call bare extend Legion::Extensions::Core without the guard' do
      # The guarded form must be "extend ... if Legion::Extensions.const_defined?"
      # A bare unguarded extend would appear as: extend Legion::Extensions::Core
      # on its own line / without the conditional.
      bare_extend = source.lines.any? do |line|
        line.strip.start_with?('extend Legion::Extensions::Core') &&
          !line.include?('const_defined?')
      end
      expect(bare_extend).to be false
    end

    it 'declares trigger_words including outlook, email, mail, inbox' do
      expect(source).to include("'outlook'", "'email'", "'mail'", "'inbox'")
    end

    it 'declares remote_invocable? returning false' do
      expect(source).to match(/def self\.remote_invocable\?/)
      expect(source).to include('false')
    end
  end

  # -------------------------------------------------------------------------
  # Client — runners are included after requires, not at require time
  # -------------------------------------------------------------------------
  describe 'client.rb load order' do
    let(:client_source) do
      File.read(File.join(LIB_DIR, 'legion', 'extensions', 'outlook', 'client.rb'))
    end

    it 'includes Runners::Messages' do
      expect(client_source).to include('include Runners::Messages')
    end

    it 'includes Helpers::Client' do
      expect(client_source).to include('include Helpers::Client')
    end
  end

  # -------------------------------------------------------------------------
  # Runners::Messages DEFINITION metadata
  # -------------------------------------------------------------------------
  describe Legion::Extensions::Outlook::Runners::Messages do
    it 'declares a DEFINITION constant with list_messages metadata' do
      expect(described_module::DEFINITION).to have_key(:list_messages)
    end

    it 'marks list_messages as idempotent' do
      expect(described_module::DEFINITION[:list_messages][:idempotent]).to be true
    end

    it 'carries the outlook.* mcp prefix' do
      expect(described_module::DEFINITION[:list_messages][:mcp]).to start_with('outlook.')
    end

    def described_module
      Legion::Extensions::Outlook::Runners::Messages
    end
  end
end
