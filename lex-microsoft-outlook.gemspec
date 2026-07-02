# frozen_string_literal: true

require_relative 'lib/legion/extensions/microsoft/outlook/version'

Gem::Specification.new do |spec|
  spec.name          = 'lex-microsoft-outlook'
  spec.version       = Legion::Extensions::Microsoft::Outlook::VERSION
  spec.authors       = ['Esity']
  spec.email         = ['matthewdiverson@gmail.com']

  spec.summary       = 'LEX Microsoft Outlook'
  spec.description   = 'Connects LegionIO to Microsoft Outlook mail via the Graph API — ' \
                       'on-demand read + status-checked (202-inclusive) send, delegated-default ' \
                       'Entra auth with app-only support, and an off-by-default mailbox ingest poller.'
  spec.homepage      = 'https://github.com/LegionIO/lex-microsoft-outlook'
  spec.license       = 'MIT'
  spec.required_ruby_version = '>= 3.4'

  spec.metadata['homepage_uri'] = spec.homepage
  spec.metadata['source_code_uri'] = 'https://github.com/LegionIO/lex-microsoft-outlook'
  spec.metadata['documentation_uri'] = 'https://github.com/LegionIO/lex-microsoft-outlook'
  spec.metadata['changelog_uri'] = 'https://github.com/LegionIO/lex-microsoft-outlook/blob/main/CHANGELOG.md'
  spec.metadata['bug_tracker_uri'] = 'https://github.com/LegionIO/lex-microsoft-outlook/issues'
  spec.metadata['rubygems_mfa_required'] = 'true'

  spec.files = Dir.chdir(File.expand_path(__dir__)) do
    `git ls-files -z`.split("\x0").reject { |f| f.match(%r{^(test|spec|features)/}) }
  end
  spec.require_paths = ['lib']

  spec.add_dependency 'base64', '>= 0.1'
  spec.add_dependency 'faraday', '>= 2.0'
  spec.add_dependency 'legion-cache', '>= 1.3.11'
  spec.add_dependency 'legion-json', '>= 1.2.1'
  spec.add_dependency 'legion-logging', '>= 1.3.2'
  spec.add_dependency 'legion-settings', '>= 1.3.14'
  spec.add_dependency 'legion-transport', '>= 1.3.9'
  # >= 0.4.1 is the published floor. The opt-in delegated :mail scope category
  # ships in lex-identity-entra 0.5.0 (LegionIO/lex-microsoft-outlook#1); it is
  # only needed at runtime when an operator enables it, so it is not a hard
  # build/load requirement and is left unpinned here to keep CI resolvable.
  spec.add_dependency 'lex-identity-entra', '>= 0.4.1'

  # Explicitly NOT lex-microsoft_teams — this gem is standalone.
  # Explicitly NOT snappy.

  spec.add_development_dependency 'rspec', '~> 3.12'
  spec.add_development_dependency 'webmock', '~> 3.18'
end
