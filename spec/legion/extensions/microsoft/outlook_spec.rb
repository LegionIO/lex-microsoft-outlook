# frozen_string_literal: true

require 'spec_helper'

GEM_ROOT = File.expand_path('../../../..', __dir__)
LIB_DIR  = File.join(GEM_ROOT, 'lib')

RSpec.describe 'lex-microsoft-outlook acceptance criteria' do
  describe 'gemspec' do
    let(:spec) { Gem::Specification.load(File.join(GEM_ROOT, 'lex-microsoft-outlook.gemspec')) }

    def runtime_deps
      spec.dependencies.select { |d| d.type == :runtime }.map(&:name)
    end

    it 'is named lex-microsoft-outlook' do
      expect(spec.name).to eq('lex-microsoft-outlook')
    end

    it 'declares lex-identity-entra as a runtime dependency' do
      expect(runtime_deps).to include('lex-identity-entra')
    end

    %w[base64 faraday legion-settings legion-logging legion-json legion-transport legion-cache].each do |dep|
      it "declares #{dep} as a runtime dependency" do
        expect(runtime_deps).to include(dep)
      end
    end

    it 'does NOT depend on lex-microsoft_teams or snappy' do
      expect(spec.dependencies.map(&:name)).not_to include('lex-microsoft_teams', 'snappy')
    end
  end

  describe 'nested namespace' do
    it 'defines Legion::Extensions::Microsoft::Outlook (not the flat Outlook)' do
      expect(defined?(Legion::Extensions::Microsoft::Outlook)).to eq('constant')
    end

    it 'lives at the require path legion/extensions/microsoft/outlook' do
      expect(File.exist?(File.join(LIB_DIR, 'legion/extensions/microsoft/outlook.rb'))).to be(true)
    end
  end

  describe 'extension entry' do
    let(:source) { File.read(File.join(LIB_DIR, 'legion/extensions/microsoft/outlook.rb')) }

    it 'guards extend Legion::Extensions::Core with const_defined?' do
      expect(source).to match(/Legion::Extensions\.const_defined\?\(:Core,\s*false\)/)
      bare = source.lines.any? do |line|
        line.strip.start_with?('extend Legion::Extensions::Core') && !line.include?('const_defined?')
      end
      expect(bare).to be(false)
    end

    it 'declares trigger_words and remote_invocable? false' do
      expect(Legion::Extensions::Microsoft::Outlook.trigger_words).to include('outlook', 'email', 'mail', 'inbox')
      expect(Legion::Extensions::Microsoft::Outlook.remote_invocable?).to be(false)
      expect(source).to match(/def self\.remote_invocable\?/)
    end

    it 'defaults ingest.enabled and ingest.store_traces to false' do
      defaults = Legion::Extensions::Microsoft::Outlook.default_settings
      expect(defaults[:ingest][:enabled]).to be(false)
      expect(defaults[:ingest][:store_traces]).to be(false)
    end
  end

  describe 'log redaction policy (whole gem)' do
    it 'never interpolates body/bodyPreview/subject/content/recipient into a log call' do
      forbidden = /log\s*[.(].*?\b(body|bodyPreview|subject|content|recipient)\b/i
      violations = []
      Dir.glob(File.join(LIB_DIR, '**', '*.rb')).each do |file|
        File.readlines(file).each_with_index do |line, idx|
          violations << "#{file}:#{idx + 1}: #{line.chomp}" if line.match?(forbidden)
        end
      end
      expect(violations).to be_empty, "Log redaction violations:\n#{violations.join("\n")}"
    end
  end

  describe 'runner definitions carry outlook.* mcp prefixes' do
    {
      Legion::Extensions::Microsoft::Outlook::Runners::Messages => %i[list_messages get_message search_messages],
      Legion::Extensions::Microsoft::Outlook::Runners::Folders  => %i[list_folders list_folder_messages],
      Legion::Extensions::Microsoft::Outlook::Runners::Send     => %i[send_mail],
      Legion::Extensions::Microsoft::Outlook::Runners::Auth     => %i[status]
    }.each do |mod, methods|
      methods.each do |m|
        it "#{mod}##{m} has an outlook.* mcp_prefix" do
          expect(mod.definitions[m][:mcp_prefix]).to start_with('outlook.')
        end
      end
    end

    it 'marks read runners idempotent and send_mail non-idempotent' do
      msgs = Legion::Extensions::Microsoft::Outlook::Runners::Messages.definitions
      expect(msgs[:list_messages][:idempotent]).to be(true)
      expect(Legion::Extensions::Microsoft::Outlook::Runners::Send.definitions[:send_mail][:idempotent]).to be(false)
    end
  end
end
